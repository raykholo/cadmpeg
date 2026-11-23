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
150     On Error GoTo Fatal
151     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
153     Set app = Application.SldWorks
    ' The launcher sets LaunchedBy first and shows the finish text itself, so the builder stays quiet then.
155     launched = (GetSetting("DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", "") = "launcher")
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
157     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
158         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
159             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
161             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
165     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
166     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
168     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
170     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
171     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
173     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
175     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
176     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
178     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
180     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
181     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
183     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
185     revision = app.RevisionNumber()
186     pieces = Split(revision, ".")
187     swMajor = CLng(pieces(0))
188     version = CStr(CLng(pieces(0)) + 1992)
189     build = "0"
190     If UBound(pieces) > 0 Then
191         build = pieces(1)
192         For i = 2 To UBound(pieces)
193             build = build & "-" & pieces(i)
        Next i
    End If
196     target = OUTPUT_FOLDER
197     Set fs = CreateObject("Scripting.FileSystemObject")
198     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
201         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
203         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
206     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
208     folder = fs.BuildPath(target, root)
209     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
211     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
212         attempt = attempt + 1
213         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
215         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
218     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
220     oldStep = app.GetUserPreferenceIntegerValue(78)
221     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
223     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
224     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
226     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
227     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
228     Set skipBuilt = CreateObject("Scripting.Dictionary")
229     runBuild = build
230     runVersion = version
231     ScanCrashes target, root, folder, version, build
232     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
233         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
235         FindBuilt target, root, version, build
236         ResolveSkips folder
    End If
238     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
240         If skipBuilt.Exists(DesignId(i)) Then
241             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
243             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
246     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
248     Set shellApp = CreateObject("WScript.Shell")
249     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
253     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
254     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
255     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped_built"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped_built"), folder & ".zip")
257     AppendLog folder, "setup", "finish", 0, 0, finishText
258     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastFinish", finishText
259     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
262     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
263     On Error Resume Next
264     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
265     Resume Cleanup
Cleanup:
267     On Error Resume Next
268     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
270     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
271     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
272     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
274     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
275     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
276     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
278     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
279     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
280     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
282     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
283     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
284     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
286     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
287     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
288     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", ""
289     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
291     If Len(finalMessage) > 0 Then
292         If Not IsUnattended() Then MsgBox finalMessage
    ElseIf Len(finishText) > 0 And Not launched And Not IsUnattended() Then
        ' A person is at the screen: show the zip in Explorer (never waits, errors ignored), then the message.
    stepLabel = currentIdentity & ": Run"
296         CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
297         Err.Clear
298         MsgBox finishText, vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function IsUnattended() As Boolean
303     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Function FinishMessage(ByVal total As Long, ByVal built As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal alreadyBuilt As Long, ByVal zipPath As String) As String
    Dim noun As String, earlier As String
308     noun = "recipes"
309     If total = 1 Then noun = "recipe"
310     If alreadyBuilt > 0 Then earlier = ", " & CStr(alreadyBuilt) & " already built in an earlier run"
311     FinishMessage = CStr(total) & " " & noun & ": " & CStr(built) & " built, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted" & earlier & " (details in FixtureBuilder.log)." & vbLf & "Next: send this zip to Dutchy in a Discord direct message:" & vbLf & zipPath
End Function

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
321     On Error GoTo Failed
322     Set doc = Nothing
323     Set loadedDocs = Nothing
324     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
325     attemptErrorsSaved = False
326     started = Timer
327     identity = DesignId(index)
328     currentIdentity = identity
329     Set mitigations = CreateObject("Scripting.Dictionary")
330     Set primaryFailures = CreateObject("Scripting.Dictionary")
331     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
332     matrixLogged = False
333     drivenCount = 0
334     Set widthDimension = Nothing
335     apiInputs = "": callInputs = ""
336     stepLabel = identity & ": preflight"
337     status = "failed"
338     files = "[]"
339     currentFolder = folder
340     message = Unsupported(index)
341     If Len(message) = 0 Then message = MissingDependency(index, folder)
342     If Len(message) = 0 Then message = VersionGate(index, major)
343     If major < 26 Then message = "needs SolidWorks 2018+"
344     If Len(message) > 0 Then
345         status = "not_scripted"
346         GoTo Finished
    End If
    stepLabel = currentIdentity & ": Exists"
349     If CandidateCount(index) = 0 And crashedUnits.Exists(identity & "|-") Then
350         message = "crashed SolidWorks in " & CStr(crashedUnits(identity & "|-")) & "; skipped"
351         AppendLog folder, identity, "crash guard", 0, 0, "skipped " & identity & ": " & message
352         status = "failed"
    ElseIf CandidateCount(index) = 0 Then
354         AttemptDesign index, folder, True
355         ClearMarker folder
356         status = "ok"
357         files = attemptFiles
    Else
359         RunProbes index, folder, started, status, message, files
    End If
361     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
364     ClearMarker folder
365     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
366     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
367     status = "failed"
368     files = "[]"
369     Resume Finished
Finished:
371     On Error GoTo ReportFailed
372     priorRows = resultRows
373     If Len(priorRows) > 0 Then priorRows = priorRows & ","
374     GoSub PersistRow
375     On Error GoTo CleanupFailed
376     EndEntity
377     If status <> "ok" Then
378         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
380         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
382         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
384         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
386         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
388         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
390     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
392         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
394         app.CloseDoc doc.GetTitle()
    End If
396     Set doc = Nothing
397     If Not loadedDocs Is Nothing Then
398         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
400             app.CloseDoc CStr(title)
        Next title
    End If
403     Set loadedDocs = Nothing
404     On Error GoTo ReportFailed
405     GoSub PersistRow
406     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
407     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
410     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
411     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
412     status = "failed"
413     files = "[]"
414     GoSub PersistRow
415     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
418     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
420     elapsed = Timer - started
421     If elapsed < 0 Then elapsed = elapsed + 86400#
422     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
426     If CandidateCount(index) > 0 And status <> "not_scripted" Then
427         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
429     resultRow = resultRow & "}"
430     resultRows = priorRows & resultRow
431     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
432     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
437     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
439     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
441     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
443     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
445     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
447     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
449     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
455     i = 1
456     Do While i <= Len(row)
457         c = Mid$(row, i, 1)
458         If c = "{" Then
459             depth = depth + 1
        ElseIf c = "}" Then
461             depth = depth - 1
        ElseIf c = Chr$(34) Then
463             token = ""
464             i = i + 1
465             Do While i <= Len(row)
466                 c = Mid$(row, i, 1)
467                 If c = "\" Then
468                     i = i + 1
469                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
471                     Exit Do
                Else
473                     token = token & c
                End If
475                 i = i + 1
            Loop
477             j = i + 1
478             Do While j <= Len(row) And Mid$(row, j, 1) = " "
479                 j = j + 1
            Loop
481             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
482             If isKey And token = key Then
483                 j = j + 1
484                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
485                     j = j + 1
                Loop
487                 If Mid$(row, j, 1) = Chr$(34) Then
488                     j = j + 1
489                     Do While j <= Len(row)
490                         c = Mid$(row, j, 1)
491                         If c = "\" Then
492                             j = j + 1
493                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
495                             Exit Do
                        Else
497                             JsonRowValue = JsonRowValue & c
                        End If
499                         j = j + 1
                    Loop
                End If
502                 Exit Function
            End If
        End If
505         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
513     Set fs = CreateObject("Scripting.FileSystemObject")
514     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
516     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
518         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
520             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
521                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
523                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
524                 depth = 0: inString = False
525                 For i = 1 To Len(text)
526                     c = Mid$(text, i, 1)
527                     If inString Then
528                         If c = "\" Then
529                             i = i + 1
                        ElseIf c = Chr$(34) Then
531                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
534                         inString = True
                    ElseIf c = "{" Then
536                         depth = depth + 1
537                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
539                         depth = depth - 1
540                         If depth = 0 Then
541                             row = Mid$(text, start, i - start + 1)
542                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
544                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
551     On Error GoTo 0
End Sub

Private Sub BeginUnit(ByVal folder As String, ByVal identity As String, ByVal candidate As String)
    ' Crash guard: the marker (recipe, candidate or "-", step label, SolidWorks version, build) is written and closed before the risky
    ' work, then the log line; ClearMarker removes it when the attempt ends, trapped failure or not. A crash leaves it behind.
    Dim channel As Integer, shown As String
558     shown = IIf(Len(candidate) > 0, candidate, "-")
559     channel = FreeFile
560     Open folder & "\inprogress.txt" For Output As #channel
561     Print #channel, identity & vbTab & shown & vbTab & "attempt" & vbTab & runVersion & vbTab & runBuild
562     Close #channel
563     AppendLog folder, identity, "start", 0, 0, "start " & identity & " candidate " & shown
End Sub

Private Sub ClearMarker(ByVal folder As String)
    Dim fs As Object
568     On Error Resume Next
569     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
571     If fs.FileExists(folder & "\inprogress.txt") Then fs.DeleteFile folder & "\inprogress.txt", True
572     Err.Clear
End Sub

Private Sub ScanCrashes(ByVal parent As String, ByVal ownName As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    ' Crash guard: an inprogress.txt left in a sibling output folder means that attempt crashed SolidWorks. It is renamed to crashed.txt
    ' (counted once) and, with the crashed.txt files of older runs, its recipe|candidate is skipped in this run, unless it was recorded on
    ' another SolidWorks version or build.
    Dim fs As Object, sub1 As Object, markerPath As String, knownPath As String, channel As Integer, textLine As String, fresh As Boolean
    Dim fields As Variant, sameBuild As Boolean, unitText As String, found As Boolean, lead As String
581     Set crashedUnits = CreateObject("Scripting.Dictionary")
582     Set fs = CreateObject("Scripting.FileSystemObject")
583     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
585     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
587         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": BuildPath"
589             markerPath = fs.BuildPath(sub1.Path, "inprogress.txt")
    stepLabel = currentIdentity & ": BuildPath"
591             knownPath = fs.BuildPath(sub1.Path, "crashed.txt")
592             found = False
    stepLabel = currentIdentity & ": FileExists"
594             If fs.FileExists(markerPath) Then
    stepLabel = currentIdentity & ": FileExists"
596                 If fs.FileExists(knownPath) Then fs.DeleteFile knownPath, True
    stepLabel = currentIdentity & ": MoveFile"
598                 fs.MoveFile markerPath, knownPath
599                 fresh = True: found = True
            ElseIf fs.FileExists(knownPath) Then
601                 fresh = False: found = True
            End If
603             If found Then
604                 lead = IIf(fresh, "previous run crashed during ", "known crash (crashed.txt): ")
605                 channel = FreeFile
606                 Open knownPath For Input As #channel
607                 Do While Not EOF(channel)
608                     Line Input #channel, textLine
609                     fields = Split(textLine, vbTab)
610                     If UBound(fields) >= 1 Then
611                         sameBuild = True
612                         If UBound(fields) >= 3 Then
613                             If Len(fields(3)) > 0 And fields(3) <> version Then sameBuild = False
                        End If
615                         If UBound(fields) >= 4 Then
616                             If Len(fields(4)) > 0 And fields(4) <> build Then sameBuild = False
                        End If
    stepLabel = currentIdentity & ": Name"
619                         unitText = fields(0) & " " & fields(1) & " (in " & sub1.Name & ")"
620                         If sameBuild Then
    stepLabel = currentIdentity & ": Exists"
622                             If Not crashedUnits.Exists(fields(0) & "|" & fields(1)) Then crashedUnits.Add fields(0) & "|" & fields(1), sub1.Name
623                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText
                        Else
625                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText & "; recorded on another SolidWorks version or build, not skipped"
                        End If
                    End If
                Loop
629                 Close #channel
            End If
        End If
    Next sub1
633     Err.Clear
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
639     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
641         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
643     If found = 0 Then
644         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
645         Exit Sub
    End If
647     Do
648         changed = False
649         For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
651             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
652                 parts = Split(DependencyIds(i), ",")
653                 For k = 0 To UBound(parts)
654                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
656                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
658                         skipBuilt.Remove dependency
659                         rebuilt = rebuilt & " " & dependency
660                         found = found - 1
661                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
667     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
668     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
672     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
677     currentIdentity = identity
678     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
680     If Len(resultRows) > 0 Then resultRows = resultRows & ","
681     resultRows = resultRows & row
682     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
683     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
688     needle = """status"":" & Quote(status) & ",""error"""
689     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
697     identity = currentIdentity
698     BeginUnit folder, identity, probeCandidate
699     matrixLogged = False
700     drivenCount = 0
701     Set widthDimension = Nothing
702     probeNote = ""
703     Set refs = CreateObject("Scripting.Dictionary")
704     Set components = CreateObject("Scripting.Dictionary")
705     Set stateChecks = New Collection
706     Set loadedDocs = New Collection
707     Set lastFeature = Nothing
708     If IsDrawing(index) Then
709         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
711         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
713         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
714         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
715         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
717         loadedDocs.Add model.GetTitle()
    Else
719         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
722     Set doc = app.NewDocument(template, 0, 0#, 0#)
723     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
725     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
727     attemptOldErrors = doc.ShowFeatureErrorDialog
728     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
730     doc.ShowFeatureErrorDialog = False
731     BuildDesign index
732     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
734         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
736     VerifyEquations
737     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
738     Set fs = CreateObject("Scripting.FileSystemObject")
739     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
740     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
741     attemptFiles = "[]"
742     If Not saveResult Then Exit Sub
743     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
745     SaveFile fs.BuildPath(folder, native)
746     If IsDrawing(index) Then
747         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
749         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
751         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
753         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
756     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
758         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
760         app.CloseDoc doc.GetTitle()
761         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
763         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
765     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
771     On Error GoTo Failed
772     helixStartKnown = False
773     helixEndKnown = False
774     AttemptDesign index, folder, saveResult
775     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
778     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
779     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
785     On Error GoTo Failed
786     If doc Is Nothing Then entityModeSaved = False
787     EndEntity
788     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
790         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
792         app.CloseDoc doc.GetTitle()
    End If
794     Set doc = Nothing
795     attemptErrorsSaved = False
796     If Not loadedDocs Is Nothing Then
797         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
799             app.CloseDoc CStr(title)
        Next title
    End If
802     Set loadedDocs = Nothing
803     Exit Sub
Failed:
805     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
806     Set doc = Nothing
807     Set loadedDocs = Nothing
808     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
813     Set fs = CreateObject("Scripting.FileSystemObject")
814     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
816         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
822     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
823     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
824     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
833     count = CandidateCount(index)
834     probesJson = ""
835     probeKept = ""
836     status = "failed"
837     For k = 1 To count
838         itemName = CandidateName(index, k)
839         elapsed = Timer - started
840         If elapsed < 0 Then elapsed = elapsed + 86400#
841         If kept And elapsed > PROBE_SECONDS Then
842             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
843             entry = ProbeEntry(itemName, False, failure, "")
844             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        ElseIf crashedUnits.Exists(currentIdentity & "|" & itemName) Then
846             failure = "crashed SolidWorks in " & CStr(crashedUnits(currentIdentity & "|" & itemName)) & " (skipped)"
847             entry = ProbeEntry(itemName, False, failure, "")
848             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
849             If Len(summary) > 0 Then summary = summary & " | "
850             summary = summary & itemName & ": " & failure
        Else
852             probeCandidate = itemName
853             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
855                 Set mitigations = CreateObject("Scripting.Dictionary")
856                 Set primaryFailures = CreateObject("Scripting.Dictionary")
857                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
859             failure = TryAttempt(index, folder, Not kept)
860             ReleaseAttempt folder
861             ClearMarker folder
862             probeCandidate = ""
863             If Len(failure) = 0 Then
864                 entry = ProbeEntry(itemName, True, "", probeNote)
865                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
866                 If Not kept Then
867                     kept = True
868                     probeKept = Left$(itemName, 60)
869                     files = attemptFiles
870                     Set keptMitigations = mitigations
871                     Set keptPrimary = primaryFailures
872                     Set keptFallback = fallbackSuccesses
                End If
            Else
875                 entry = ProbeEntry(itemName, False, failure, probeNote)
876                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
877                 If Len(summary) > 0 Then summary = summary & " | "
878                 summary = summary & itemName & ": " & failure
879                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
882         If k <= 20 Then
883             If Len(probesJson) > 0 Then probesJson = probesJson & ","
884             probesJson = probesJson & entry
        End If
    Next k
887     If kept Then
888         status = "ok"
889         Set mitigations = keptMitigations
890         Set primaryFailures = keptPrimary
891         Set fallbackSuccesses = keptFallback
    Else
893         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
900     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
901     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
906     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
908     TryTopologySelect = topology.Select4(appendSelection, data)
909     Exit Function
Failed:
911     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
916     If swMajor < 34 And Not always Then Exit Sub
917     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
918     mitigations(itemName) = mitigations(itemName) + 1
919     If primaryFailed Then
920         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
921         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
922         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
928     For Each itemName In mitigations.Keys
929         If Len(entries) > 0 Then entries = entries & " "
930         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
931         If primaryFailures.Exists(itemName) Then
932             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
935     If Len(entries) = 0 Then entries = "none"
936     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
941     For Each itemName In mitigations.Keys
942         If Len(entries) > 0 Then entries = entries & ","
943         counts = "{""count"":" & CStr(mitigations(itemName))
944         If primaryFailures.Exists(itemName) Then
945             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
947         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
949     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
954     channel = FreeFile
955     Open folder & "\FixtureBuilder.log" For Append As #channel
956     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
959     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
964     Set fs = CreateObject("Scripting.FileSystemObject")
965     If Len(tried) > 0 Then tried = tried & "; "
966     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
968     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
975     Set fs = CreateObject("Scripting.FileSystemObject")
976     Select Case kind
        Case "part"
978             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
980             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
982             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
984     If Len(override) > 0 Then
985         candidate = TryTemplate(override, tried)
986         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
989     defaultTemplate = app.GetUserPreferenceStringValue(preference)
990     If Len(defaultTemplate) > 0 Then
991         candidate = TryTemplate(defaultTemplate, tried)
992         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
995     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
997     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
999     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
1001     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
1003     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
1005     extension = fs.GetExtensionName(filename)
1006     For Each folder In Split(folders, ";")
1007         folder = Trim$(CStr(folder))
1008         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
1010             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1011             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
1013             match = fs.BuildPath(folder, "*." & extension)
1014             If Len(tried) > 0 Then tried = tried & "; "
1015             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
1017             If fs.FolderExists(folder) Then
1018                 match = Dir$(match)
1019                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
1021                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1022                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1023                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1028     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1032     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
1038     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1039     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
1045     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1047     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1049     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
1051     Set manager = doc.Extension.CustomPropertyManager("")
1052     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1054         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1056         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
1059     configs = doc.GetConfigurationNames()
1060     If Not IsEmpty(configs) Then
1061         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
1063             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1064             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1066                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1068                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1076     text = Replace(text, "\", "\\")
1077     text = Replace(text, Chr$(34), "\" & Chr$(34))
1078     text = Replace(text, vbCr, "\r")
1079     text = Replace(text, vbLf, "\n")
1080     text = Replace(text, vbTab, "\t")
1081     For code = 0 To 31
1082         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1084     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1089     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
1090     Set regex = CreateObject("VBScript.RegExp")
1091     regex.Global = True
1092     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
1093     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1098     Set stream = CreateObject("ADODB.Stream")
1099     stream.Type = 2
1100     stream.Charset = "utf-8"
1101     stream.Open
1102     stream.WriteText text
1103     stream.Position = 0
1104     stream.Type = 1
1105     stream.Position = 3
1106     Set binaryStream = CreateObject("ADODB.Stream")
1107     binaryStream.Type = 1
1108     binaryStream.Open
1109     stream.CopyTo binaryStream
1110     binaryStream.SaveToFile path, 2
1111     binaryStream.Close
1112     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
1116     If itemName = "last" Then
1117         Set Ref = lastFeature
    Else
1119         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
1124     Require feature, "Feature API returned no feature"
1125     Set lastFeature = feature
1126     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
1128     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
1132     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
1136     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1142     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1144     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1146     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1149     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1151     If TypeOf entity Is SldWorks.SketchSegment Then
1152         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1154         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1156         Set topology = entity
1157         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1161             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1162             selected = TryTopologySelect(topology, appendSelection, data)
1163             afterSelect = before
1164             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1166                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1167                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1168                 If Select4Grew(appendSelection, before, afterSelect) Then
1169                     RecordMitigation "select4-false-but-selected", True
1170                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1171                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1176             selected = topology.Select4(appendSelection, data)
        End If
1178         If Not selected Then
1179             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
1180             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1182             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1183                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1185             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1193     If appendSelection Then
1194         Select4Grew = (after = before + 1)
    Else
1196         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1205     If Not appendSelection Then Exit Function
1206     RecordMitigation "multiselect2-append-count", True
1207     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1208     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1209     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1210     If after <> before + 1 Then Exit Function
1211     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1212     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1218     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1219     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1220     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1221     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1228     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1230     bodies = PartDocument(doc).GetBodies2(0, False)
1231     If Not IsEmpty(bodies) Then
1232         For Each body In bodies
1233             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1235                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1238                 entities = body.GetEdges()
            End If
1240             If Not IsEmpty(entities) Then
1241                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1243                     closeFlag = entity.GetClosestPointOn(x, y, z)
1244                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1245                     matches = False
1246                     If distance <= 0.0000001 ^ 2 Then
1247                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1249                             normal = entity.Normal
1250                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1253                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1255                             tangent = curve.Evaluate2(closeFlag(3), 1)
1256                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1257                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1260                     If matches Then
1261                         count = count + 1
1262                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1268     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1274     doc.ClearSelection2 True
1275     If Not face Is Nothing Then
1276         sketchPlane = "face"
1277         Pick face, False, 0
    Else
1279         sketchPlane = plane
1280         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1282         Set feature = doc.FirstFeature()
1283         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1285             If feature.GetTypeName2() = "RefPlane" Then
1286                 If count = wanted Then Exit Do
1287                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1290             Set feature = feature.GetNextFeature()
        Loop
1292         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1294         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1295         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1297             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1298             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1300             doc.ClearSelection2 True
1301             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1303             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1307     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1309     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1314     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1316     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1317     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1318     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1320     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1322     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1323     Require active, "Assembly activation failed"
1324     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1326     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1327     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1329     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1330     Set components(itemName) = component
1331     Ground component, grounded
1332     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1337     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1339     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1340     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1342         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1345         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1351     Set assemblyDoc = doc
1352     On Error GoTo Failed
1353     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1355     Set doc = component.GetModelDoc2()
1356     Require doc, "Component model is not loaded"
1357     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1358     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1360     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1361     Require ComponentGeom, "Component entity mapping failed"
1362     Exit Function
Failed:
1364     message = "(line " & CStr(Erl) & "): " & Err.Description
1365     Set doc = assemblyDoc
1366     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1374     If Left$(probeCandidate, 4) <> "face" Then
1375         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1376         Exit Function
    End If
1378     Set assemblyDoc = doc
1379     On Error GoTo Failed
1380     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1382     Set doc = component.GetModelDoc2()
1383     Require doc, "Component model is not loaded"
1384     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1385     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1387     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1389     faces = edge.GetTwoAdjacentFaces2()
1390     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1391     For i = LBound(faces) To UBound(faces)
1392         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1394         normal = face.Normal
1395         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1397         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1398             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1399             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1401                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1402                 Exit For
            End If
        End If
    Next i
1406     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1407     Exit Function
Failed:
1409     message = "(line " & CStr(Erl) & "): " & Err.Description
1410     Set doc = assemblyDoc
1411     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1416     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1420     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1426     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1427     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1431         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1433         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1434         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1435         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1436         upper = 0#
1437         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1439         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1440         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1443     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1444     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1454     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1456     bodies = PartDocument(doc).GetBodies2(0, False)
1457     If Not IsEmpty(bodies) Then
1458         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1460             entities = body.GetFaces()
1461             If Not IsEmpty(entities) Then
1462                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1464                     closeFlag = entity.GetClosestPointOn(x, y, z)
1465                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1467                         Set surface = entity.GetSurface()
1468                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1470                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1472                                 params = surface.CylinderParams
1473                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1474                                 If length > 0 Then
1475                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1476                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1477                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1478                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1479                                     If size > 0.000000001 Then
1480                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1481                                             count = count + 1
1482                                             Set CylinderFace = entity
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
1493     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1498     Set assemblyDoc = doc
1499     On Error GoTo Failed
1500     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1502     Set doc = component.GetModelDoc2()
1503     Require doc, "Component model is not loaded"
1504     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1505     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1507     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1508     Require ComponentCylinderGeom, "Component entity mapping failed"
1509     Exit Function
Failed:
1511     message = "(line " & CStr(Erl) & "): " & Err.Description
1512     Set doc = assemblyDoc
1513     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1522     box = component.GetBox(False, False)
1523     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1524     If nx <> 0 Then
1525         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1527         index = 1: sign = ny: plane = py
    Else
1529         index = 2: sign = nz: plane = pz
    End If
1531     a = sign * (box(index) - plane)
1532     b = sign * (box(index + 3) - plane)
1533     low = a: high = b
1534     If b < a Then
1535         low = b: high = a
    End If
1537     centre = (low + high) / 2
1538     If wantOutside Then
1539         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1541         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1543     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1550     Set surface = entity.GetSurface()
1551     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1553     params = surface.CylinderParams
1554     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1555     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1560     For Each item In values
1561         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1567     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1569     For Each key In components.Keys
1570         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1572         map(CStr(key)) = CStr(component.Name2)
    Next key
1574     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1585     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1586         RecordMitigation "showconfiguration-already-active", False, True
1587         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1590     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1592     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1593     If nowActive = configName Then
1594         If Not shown Then
1595             RecordMitigation "showconfiguration-false-but-active", True, True
1596             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1598         Exit Sub
    End If
1600     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1609     Set configManager = doc.ConfigurationManager
1610     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1612     existing = doc.GetConfigurationNames()
1613     If Not IsEmpty(existing) Then
1614         For Each item In existing
1615             If Len(names) > 0 Then names = names & ", "
1616             names = names & CStr(item)
1617             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1621     Set config = configManager.ActiveConfiguration
1622     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1624     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1627     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1628     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1630     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1632     If config.Name <> configName Then
1633         RecordMitigation "configuration-activate-after-add", True, True
1634         ActivateConfiguration doc, configName, "the new configuration"
1635         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1637     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1640         instance = CStr(components(CStr(item)).Name2)
1641         statuses = ""
1642         For attempt = 0 To 1
1643             If attempt = 1 Then
1644                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1646                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1649             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1651             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1652             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1653             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1655             status = component.SetSuppression2(0)
1656             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1657             If status = swSuppressionChangeOk Then
1658                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1659                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1660                 Exit For
            End If
        Next attempt
1663         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1665     wanted = master
1666     If requestedActive <> "master" Then wanted = configName
1667     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1669     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1671     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1672     Set entry = CreateObject("Scripting.Dictionary")
1673     entry("kind") = "configuration"
1674     entry("master") = master
1675     entry("name") = configName
1676     entry("active") = wanted
1677     entry("targets") = targets
1678     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1680     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1688     Set configManager = doc.ConfigurationManager
1689     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1691     Set config = configManager.ActiveConfiguration
1692     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1694     states = config.GetDisplayStates()
1695     If Not IsEmpty(states) Then
1696         For Each item In states
1697             If Len(names) > 0 Then names = names & ", "
1698             names = names & CStr(item)
1699             defaultState = CStr(item)
1700             count = count + 1
        Next item
    End If
1703     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1704     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1706     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1708     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1709     For Each item In targets
1710         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1712         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1714         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1716             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1718             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1720             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1721             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1724     wanted = defaultState
1725     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1727     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1728     Set entry = CreateObject("Scripting.Dictionary")
1729     entry("kind") = "display_state"
1730     entry("default") = defaultState
1731     entry("name") = stateName
1732     entry("active") = wanted
1733     entry("targets") = targets
1734     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1736     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1741     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1743     everyComponent = AssemblyDocument(model).GetComponents(True)
1744     If Not IsEmpty(everyComponent) Then
1745         For Each item In everyComponent
1746             Set component = item
    stepLabel = currentIdentity & ": Name2"
1748             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1751     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1759     existing = model.GetConfigurationNames()
1760     For Each item In existing
1761         If Len(names) > 0 Then names = names & ", "
1762         names = names & CStr(item)
1763         count = count + 1
1764         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1766     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1768     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1770     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1772     active = config.Name
1773     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1774     Set instanceMap = entry("components")
1775     For Each item In existing
1776         ActivateConfiguration model, CStr(item), "saved configuration"
1777         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1779         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1781             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1782             Set component = parts(CStr(instanceMap(label)))
1783             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1785             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1788     ActivateConfiguration model, active, "saved configuration (reactivating)"
1789     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1794     Set parts = SavedComponents(model)
1795     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1797     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1799         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1800         Set component = parts(CStr(instanceMap(label)))
1801         expected = swComponentVisible
1802         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1804         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1812     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1814     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1816     states = config.GetDisplayStates()
1817     For Each item In states
1818         If Len(names) > 0 Then names = names & ", "
1819         names = names & CStr(item)
1820         count = count + 1
1821         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1823     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1825     CheckVisibility model, entry, CStr(entry("active"))
1826     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1828         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1829         CheckVisibility model, entry, CStr(item)
    Next item
1831     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1838     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1839     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1840     Require model, "The saved assembly could not be reopened to read its states back"
1841     On Error GoTo Failed
1842     For Each entry In stateChecks
1843         If Len(report) > 0 Then report = report & "; "
1844         If CStr(entry("kind")) = "configuration" Then
1845             report = report & ReadBackConfiguration(model, entry)
        Else
1847             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1851     app.CloseDoc model.GetTitle()
1852     CheckSavedStates = "saved file read back: " & report
1853     Exit Function
Failed:
1855     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1857     app.CloseDoc model.GetTitle()
1858     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1863     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1865     Set feature = doc.FirstFeature()
1866     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1868         If feature.GetTypeName2() = "RefPlane" Then
1869             If count = wanted Then Exit Do
1870             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1873         Set feature = feature.GetNextFeature()
    Loop
1875     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1877     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1879     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1880     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1882         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1883         Require feature, "Reference plane failed"
1884         Set feature = NewestFeature()
    End If
1886     Require feature, "Reference plane failed"
1887     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1893     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1895     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1897     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1898     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1900     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1902     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1904     doc.ClearSelection2 True
1905     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1907     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1908     Set WorldAxis = NewestFeature()
1909     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1915     Set vertex = edge.GetStartVertex()
1916     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1918     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1920     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1921     For i = 0 To 1
1922         Set vertex = vertices(i)
1923         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1925         point = vertex.GetPoint()
1926         If PointDistance(point, startPoint) <= 0.0000001 Then
1927             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1929             radii(i) = endRadius
        Else
1931             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1934     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1935     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1939     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1945     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1946     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1948     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1953     ReDim result(LBound(values) To UBound(values))
1954     For i = LBound(values) To UBound(values)
1955         result(i) = CDbl(values(i))
    Next i
1957     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1962     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1964     Set point = app.GetMathUtility().CreatePoint(coordinates)
1965     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1967     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1969     Set point = point.MultiplyTransform(sketchTransform)
1970     Require point, "Math point transform failed"
1971     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1974         values = point.ArrayData
1975         RecordMitigation "arraydata-copy-always"
1976         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1977             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1979             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1983         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1994     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1995     matrix = TransformValues(sketchTransform)
1996     If Not MatrixUsable(matrix) Then Exit Function
1997     localValues = MatrixPoint(matrix, x, y, z)
1998     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1999     RecordMitigation "localpoint-arraydata-mismatch"
2000     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
2003     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
2012     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
2013     If planar Then
2014         mapped = PlaneMap(x, y, z)
2015         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
2016             RecoverLocalPoint = mapped
2017             Exit Function
        End If
    End If
2020     RecordMitigation "localpoint-zero-detected"
2021     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
2022     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
2023     If Not matrixLogged Then
2024         If IsArray(matrix) Then
2025             note = note & " matrix=" & NumberList(matrix)
        Else
2027             note = note & " matrix=unavailable"
        End If
2029         matrixLogged = True
    End If
2031     If MatrixUsable(matrix) Then
2032         localValues = MatrixPoint(matrix, x, y, z)
2033         If planar Then
2034             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
2035                 RecordMitigation "localpoint-matrix-mismatch"
2036                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
2037                 localValues = Empty
            End If
        End If
2040         If IsArray(localValues) Then
2041             RecordMitigation "localpoint-matrix"
2042             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
2043             RecoverLocalPoint = localValues
2044             Exit Function
        End If
    End If
2047     If planar Then
2048         RecordMitigation "localpoint-planemap"
2049         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
2050         RecoverLocalPoint = mapped
2051         Exit Function
    End If
2053     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
2054     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
2060     On Error GoTo Failed
2061     TransformValues = sketchTransform.ArrayData
2062     Exit Function
Failed:
2064     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
2070     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2080     If Not IsArray(matrix) Then Exit Function
2081     first = LBound(matrix)
2082     If UBound(matrix) - first < 12 Then Exit Function
2083     For i = 0 To 12
2084         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2086     For i = 0 To 2
2087         For j = 0 To 2
2088             dot = 0#
2089             For k = 0 To 2
2090                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2092             expected = 0#
2093             If i = j Then expected = 1#
2094             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2097     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2103     first = LBound(matrix)
2104     scaleFactor = CDbl(matrix(first + 12))
2105     For j = 0 To 2
2106         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2108     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2113     For i = LBound(values) To UBound(values)
2114         If i > LBound(values) Then text = text & ","
2115         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2117     NumberList = text
End Function

Private Sub BeginEntity()
2121     If swMajor < 34 Then Exit Sub
2122     oldAddToDB = doc.SketchManager.AddToDB
2123     entityModeSaved = True
2124     doc.SketchManager.AddToDB = True
2125     RecordMitigation "addtodb-always"
2126     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
2130     If Not entityModeSaved Then Exit Sub
2131     doc.SketchManager.AddToDB = oldAddToDB
2132     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2138     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2140     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2142     Set display = doc.AddDimension2(x, y, z)
2143     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2145     Set value = display.GetDimension2(0)
2146     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2148     value.SystemValue = size
2149     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2156     Set equations = doc.GetEquationMgr()
2157     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2159     index = equations.Add2(equations.GetCount(), text, True)
2160     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2166     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2168     text = """" & target.FullName & """ = " & rightSide
2169     AddEquation text
2170     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2171     Set drivenDimensions(drivenCount) = target
2172     drivenExpected(drivenCount) = expected
2173     drivenLabels(drivenCount) = label & ": " & text
2174     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2179     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2181         measured = drivenDimensions(i).SystemValue
2182         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2190     Set feature = doc.FeatureByPositionReverse(0)
2191     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2193         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2195     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2201     Set feature = doc.FirstFeature()
2202     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2204         If feature.GetTypeName2() = wanted Then
2205             Set FindFeature = feature
2206             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2209         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2215     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2216     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
2222     bodies = SolidBodies()
2223     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2225         properties = body.GetMassProperties(1#)
2226         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2228     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2234     bodies = SolidBodies()
2235     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2237         properties = body.GetMassProperties(1#)
2238         total = total + CDbl(properties(LBound(properties) + 3))
2239         For i = 0 To 2
2240             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2243     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2244     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2251     direction(axisIndex) = side
2252     bodies = SolidBodies()
2253     first = True
2254     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2256         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2257         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2262         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2263         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2269     measured = MeasuredVolume()
2270     tolerance = 0.0001 * Abs(expected)
2271     If tolerance < 0.05 Then tolerance = 0.05
2272     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2273     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2278     measured = MeasuredExtreme(axisIndex, side)
2279     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2280     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2281     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2286     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2287     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2288     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2293     Set feature = FindFeature("SheetMetal")
2294     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2296     Set sheetData = feature.GetDefinition()
2297     Require sheetData, "Sheet-Metal feature data unavailable"
2298     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2303             Set allowance = sheetData.GetCustomBendAllowance()
2304             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2306             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2308             measured = allowance.KFactor
    End Select
2310     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2311     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2315     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2316     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2322     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2324         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2325         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2327         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2329         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2332     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2334     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2335     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2345     baseRoute = ""
2346     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2347     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2348     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2350     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2351     If Not feature Is Nothing Then
2352         baseRoute = "insert"
2353         Set BaseFlangeFeature = feature
2354         Exit Function
    End If
2356     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2360     RecordMitigation "baseflange-doc-example", True, True
2361     PrepareBaseFlange profileFeature, kFactor, False
2362     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2364     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2365     If Not feature Is Nothing Then
2366         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2368         Set sheet = FindFeature("SheetMetal")
2369         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2371         Set sheetData = sheet.GetDefinition()
2372         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2374         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2376         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2378         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2380         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2382         sheetData.ReleaseSelectionAccess
2383         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2384         baseRoute = "insert"
2385         Set BaseFlangeFeature = feature
2386         Exit Function
    End If
2388     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2390     RecordMitigation "baseflange-featuredata", True, True
2391     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2392     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2394     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2395     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2397     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2399     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2402     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2404         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2406         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2409         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2412     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2414     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2416     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2418     Set feature = doc.FeatureManager.CreateFeature(baseData)
2419     If Not feature Is Nothing Then
2420         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2421         baseRoute = "featuredata"
2422         Set BaseFlangeFeature = feature
2423         Exit Function
    End If
2425     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2426     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2432     Set flange = FindFeature("SMBaseFlange")
2433     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2435     Set baseFlangeData = flange.GetDefinition()
2436     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2438     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2439     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2441         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2443         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2446         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2448         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2451     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2453     baseFlangeData.ReleaseSelectionAccess
2454     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2455     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2460     near = MeasuredExtreme(axisIndex, -side)
2461     far = MeasuredExtreme(axisIndex, side)
2462     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2463         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2465         BaseFlangeSide = "wrong"
    Else
2467         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2472     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2477     doc.EditUndo2 1
2478     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2487     Set profileFeature = lastFeature
2488     Require profileFeature, "Base flange profileFeature sketch missing"
2489     origin = planeOffset * 1000#
2490     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2492     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2493     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2494     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2495     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2497         RecordMitigation "baseflange-thicken-reverse", True, True
2498         BaseFlangeUndo
2499         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2500         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2501         If verdict = "ok" Then
2502             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2504             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2507             RecordMitigation "baseflange-reverse-direction", True, True
2508             BaseFlangeUndo
2509             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2510             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2511             If verdict = "ok" Then
2512                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2514                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2517                 RecordMitigation "baseflange-modify-reverse", True, True
2518                 BaseFlangeUndo
2519                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2520                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2521                 For Each member In Array("ReverseThickness", "ReverseDirection")
2522                     If verdict = "ok" Then Exit For
2523                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2524                     FlipBuiltBaseFlange CStr(member), tried
2525                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2526                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2527                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2528                         FlipBuiltBaseFlange CStr(member), tried
2529                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2532                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2533                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2537     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2538     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2547     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2549     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2550     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2552     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2554     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2556     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2558     Set profileSketch = doc.SketchManager.ActiveSketch
2559     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2561     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2562     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2563     If IsArray(spanStart) Then
2564         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2565         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2566         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2570         doc.ClearSelection2 True
2571         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2573         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2575         segments = profileSketch.GetSketchSegments()
2576         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2577         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2579         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2581         Set endPoint = profileLine.GetEndPoint2()
2582         Require startPoint, "Converted flange edge has no start point"
2583         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2585         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2587         pb = Array(endPoint.X, endPoint.Y, 0#)
2588         count = 4
    End If
2590     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2591     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2592     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2593     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2594     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2595     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2596     For i = 0 To count - 2
2597         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2598         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2600         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2601         EndEntity
2602         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2605     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2607     doc.SketchManager.InsertSketch True
2608     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2612     Set flangeEdges(0) = edge
2613     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2614     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2622     ReDim edges(count - 1)
2623     ReDim sketches(count - 1)
2624     For i = 0 To count - 1
2625         Set edges(i) = flangeEdges(i)
2626         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2629     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2630     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2631     edgeList = edges
2632     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2634     result = flangeData.AddEdges(edgeList, sketchList)
2635     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2637     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2639     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2641     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2643     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2645     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2647     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2649     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2651     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2653     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2655     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2656     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2658         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2660         flangeData.UseReliefRatio = (reliefMode = 1)
2661         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2663             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2666             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2668             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2672     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2673     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2675     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2676     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2678     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2679     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2680         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2682     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2688     If reliefType = swCornerCircularRelief Then
2689         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2691         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2693         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2695         kept = cornerItem.SlotLength
    Else
2697         Exit Sub
    End If
2699     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2706     lengthMode = probeCandidate
2707     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2708     MultiEdgeLength = height
2709     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2710     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2711     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2721     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2723     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2725     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2726     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2728     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2730     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2731     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2735         RecordMitigation "corner-relief-body-scope", True, True
2736         bodyList = SolidBodies()
2737         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2738         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2740         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2742         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2743         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2744         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2745         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2747         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2748         If reliefError = swCornerReliefError_InvalidBody Then
2749             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2751             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2752             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2754             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2756         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2758     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2759     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2760     For index = LBound(corners) To UBound(corners)
2761         Set cornerItem = corners(index)
2762         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2764             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2766             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2768             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2773     For index = LBound(corners) To UBound(corners)
2774         Set cornerItem = corners(index)
2775         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2778     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2779     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2780     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2790     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2792     b = edge.GetEndVertex().GetPoint()
2793     length = PointDistance(a, b)
2794     If kind = "width" Then
2795         If PointDistance(corner, b) < 0.000000001 Then
2796             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2798             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2800         startAt = firstValue: endAt = firstValue + secondValue
    Else
2802         k = 0
2803         For i = 1 To 2
2804             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2806         If b(k) < a(k) Then
2807             swap = a: a = b: b = swap
        End If
2809         startAt = firstValue: endAt = length - secondValue
    End If
2811     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2812     For i = 0 To 2
2813         unit(i) = (b(i) - a(i)) / length
2814         startPoint(i) = a(i) + unit(i) * startAt
2815         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2817     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2824     first = LBound(matrix)
2825     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2826     length = Sqr(du * du + dv * dv)
2827     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2828     nu = -dv / length: nv = du / length
2829     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2830     If component * side < 0 Then
2831         nu = -nu: nv = -nv: component = -component
    End If
2833     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2834     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2845     candidate = probeCandidate
2846     If Len(candidate) = 0 Then candidate = "reverse-false"
2847     reverseSide = (Right$(candidate, 12) = "reverse-true")
2848     before = MeasuredExtreme(hemAxis, 1)
2849     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2850     target(0) = x: target(1) = y: target(2) = z
2851     If Left$(candidate, 15) = "edge-other-face" Then
2852         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2855     doc.ClearSelection2 True
2856     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2857     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2859     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2860     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2862     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2863     after = MeasuredExtreme(hemAxis, 1)
2864     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2865     added = volumeAfter - volumeBefore
2866     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2867     If added < 0.001 Then
2868         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2869         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2871     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2872     middle = before - thickness * 1000# / 2#
2873     delta = centroid - middle
2874     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2875     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2876     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2877     probeNote = noteText
2878     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2883     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2884     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2885         RecordMitigation "hem-edge-at-flange-top", False, True
2886         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2891     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2901     matrix = view.ModelToViewTransform.ArrayData
2902     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2903     first = LBound(matrix)
2904     For i = 0 To 5
2905         ones = 0
2906         zeros = 0
2907         For j = 0 To 2
2908             If i < 3 Then
2909                 value = CDbl(matrix(first + 3 * i + j))
            Else
2911                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2913             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2914             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2916         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2918     For i = 0 To 2
2919         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2926     first = LBound(matrix)
2927     For j = 0 To 2
2928         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2930     For i = 0 To 2
2931         For j = 0 To 2
2932             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2935     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2939     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2947     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2952     For i = 0 To 2
2953         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2955     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2961     stored = record(key)
2962     If convert = 0 Then
2963         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2965         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2976     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2978     matrix = view.ModelToViewTransform.ArrayData
2979     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2981     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2982     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2983     Set found = New Collection
2984     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2986         Set curve = entity.GetCurve()
2987         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2989             If curve.IsLine() Then
2990                 Set record = CreateObject("Scripting.Dictionary")
2991                 record("kind") = "line"
2992                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2994                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2996                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2998                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
3001                 parameters = curve.CircleParams
3002                 Set record = CreateObject("Scripting.Dictionary")
3003                 record("kind") = "circle"
3004                 Set record("entity") = entity
3005                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
3007                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
3012     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3013     chosen = -1
3014     For convert = 0 To 1
3015         ok = True
3016         For Each record In found
3017             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3018             If record("kind") = "line" Then
3019                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3022         If ok Then
3023             chosen = convert
3024             Exit For
        End If
    Next convert
3027     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3028     spaceName = IIf(chosen = 0, "model", "view")
3029     For Each record In found
3030         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3031         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3033     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3039     For Each record In records
3040         If record("kind") = "line" Then
3041             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3042                 Set PlanSingle = record
3043                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3052     For Each record In records
3053         If record("kind") = "circle" Then
3054             If NearFlat(record("a"), point) Then
3055                 Set PlanReference = record
3056                 Exit Function
            End If
        End If
    Next record
3060     For Each record In records
3061         If record("kind") = "line" Then
3062             a = record("a")
3063             b = record("b")
3064             runX = b(0) - a(0)
3065             runY = b(1) - a(1)
3066             size = Sqr(runX * runX + runY * runY)
3067             If size > 0.000000001 Then
3068                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3069                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3070                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3071                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3072                         Set PlanReference = record
3073                         Exit Function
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
3085     dx = second(0) - first(0)
3086     dy = second(1) - first(1)
3087     length = Sqr(dx * dx + dy * dy)
3088     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3089     Set lineRecord = PlanSingle(records, first, second)
3090     If Not lineRecord Is Nothing Then
3091         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3093         DimensionPlan.Add lineRecord
3094         Exit Function
    End If
3096     Set one = PlanReference(records, first, dx / length, dy / length)
3097     Set two = PlanReference(records, second, dx / length, dy / length)
3098     If one Is Nothing Or two Is Nothing Then Exit Function
3099     If one Is two Then Exit Function
3100     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3102     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3104     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3108     On Error GoTo Failed
3109     Pick entity, appendSelection, 0
3110     TryPick = True
3111     Exit Function
Failed:
3113     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3120     doc.ClearSelection2 True
3121     If source Is Nothing Then
3122         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3124         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3127         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3129         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3131         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3133     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3135     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3137     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3138         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3140         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3142         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3144         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3145         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3147     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3153     For Each record In plan
3154         If Len(kinds) > 0 Then kinds = kinds & "+"
3155         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3158     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3160     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3162     doc.ClearSelection2 True
3163     Set pickView = view
3164     i = 0
3165     For Each record In plan
3166         If Not TryPick(record("entity"), i > 0) Then
3167             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3169             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3170             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3172         i = i + 1
    Next record
3174     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3176     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3178     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3180     Set display = doc.AddDimension2(textX, textY, 0#)
3181     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3183     Set dimensionValue = display.GetDimension2(0)
3184     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3186     measured = dimensionValue.SystemValue / 0.001
3187     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3189     doc.ClearSelection2 True
3190     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3196     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3198     Set view = drawingInterface.GetFirstView()
3199     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3201         Set display = view.GetFirstDisplayDimension5()
3202         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3204             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3205             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3207             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3209             If seen.Exists(key) Then
3210                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3213                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3216             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3219         Set view = view.GetNextView()
    Loop
3221     For i = LBound(expected) To UBound(expected)
3222         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3224         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3225         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3227             seen.Remove key
        Else
3229             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3233     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3234     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3245     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3247     Set sheetObject = drawingInterface.GetCurrentSheet()
3248     Require sheetObject, "The new drawing has no current sheet"
3249     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3251     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3252     labels = Array("base", "vertical", "beside")
3253     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3254     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3255     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3256     For k = 0 To 2
3257         Set activeView = views(k)
3258         axes(k) = ViewDrop(activeView)
3259         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3261         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3263     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3264     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3265     ReDim expected(UBound(dims))
3266     For index = 0 To UBound(dims)
3267         dimensionItem = dims(index)
3268         expected(index) = CDbl(dimensionItem(0))
3269         chosenView = -1
3270         For k = 0 To 2
3271             If Not cacheDone(k) Then
3272                 Set activeView = views(k)
3273                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3274                 cacheDone(k) = True
            End If
3276             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3277             If Not plan Is Nothing Then
3278                 chosenView = k
3279                 Exit For
            End If
        Next k
3282         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3283         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3285         outline = activeView.GetOutline()
3286         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3287         text = ""
    stepLabel = currentIdentity & ": Count"
3289         For k = 0 To plan.Count - 1
3290             If k > 0 Then text = text & " + "
3291             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3294         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3296     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3303     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3305     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3306     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3308     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3309     If Err.Number = 0 Then SaveFile path
3310     failureNumber = Err.Number
3311     failure = Err.Description
3312     failingStep = stepLabel
3313     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3315     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3316     stepLabel = failingStep
3317     On Error GoTo 0
3318     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3319     stepLabel = currentIdentity & ": DXF file check"
3320     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3322     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3324     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3326     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3331     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3332     Set BreakCornerFeature = NewestFeature()
3333     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3335     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3341     Set FoldedFlatPattern = FindFeature("FlatPattern")
3342     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3344     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3345     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3346     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3358     along = distance: across = distance * Tan(angle)
3359     If wantFlipped Then
3360         wanted = across: other = along
    Else
3362         wanted = along: other = across
    End If
3364     flipBit = wantFlipped
3365     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3367         doc.ClearSelection2 True
3368         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3369         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3371         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3372         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3373         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3375         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3376         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3377         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3378         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3379         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3381         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3383         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3385         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3386         flipBit = Not flipBit
    Next attempt
3388     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3389     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3396     RecordMitigation "fillet3-variable-doc-example", True, True
3397     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3399     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3401         doc.ClearSelection2 True
3402         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3405     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3406     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3417     RecordMitigation "fillet-variable-featuredata", True, True
3418     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3419     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3420     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3422     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3424     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3425     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3427     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3428     Set edgeArray(0) = edge
3429     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3431     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3433     count = filletData.FilletItemsCount
3434     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3436         RecordMitigation "fillet-variable-access-selections", True, True
3437         firstCount = count
3438         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3439         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3441         accessed = filletData.AccessSelections(doc, Nothing)
3442         failureNumber = Err.Number
3443         failure = Err.Description
3444         Err.Clear
3445         On Error GoTo 0
3446         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3450             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3451             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3453         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3455         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3457         count = filletData.FilletItemsCount
3458         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3460             If accessed Then filletData.ReleaseSelectionAccess
3461             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3463         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3466     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3468     Set ends(1) = edge.GetEndVertex()
3469     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3471         Set filletItem = filletData.GetFilletItemAtIndex(index)
3472         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3473         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3475         point = filletItem.GetPoint()
3476         failure = Err.Description
3477         If Err.Number <> 0 Then point = Empty
3478         Err.Clear
3479         On Error GoTo 0
3480         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3481         matched = -1
3482         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3484             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3486         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3487         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3488         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3490         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3493     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3495     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3496     If VariableFilletFeatureData Is Nothing Then
3497         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3499         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function IsFilletCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable fillet (VARIABLE_FILLET_CANDIDATES of the Python twin).
3505     IsFilletCandidate = (itemName = "fillet3-edge-vertices-mark1" Or itemName = "featurefillet-edge-vertices-mark1" Or itemName = "fillet3-edge-vertices-mark0" Or itemName = "modeldoc-fillet3-edge-vertices-mark1")
End Function

Private Sub NoteAdd(ByVal text As String)
    ' Append to the probe note; a failed probe keeps it too.
3510     If Len(probeNote) > 0 Then probeNote = probeNote & "; "
3511     probeNote = probeNote & text
End Sub

Private Function SelectionDetail() As String
    ' Every selected object as a type letter and its mark (E edge, V vertex, S sketch, R ref curve, F feature, ? other); never fatal.
    Dim total As Long, i As Long, letter As String, shown As String
3517     On Error Resume Next
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3519     total = doc.SelectionManager.GetSelectedObjectCount2(-1)
3520     If Err.Number <> 0 Then
3521         Err.Clear
3522         SelectionDetail = "sel=?"
3523         Exit Function
    End If
3525     For i = 1 To total
3526         If i > 6 Then Exit For
    stepLabel = currentIdentity & ": GetSelectedObjectType3"
3528         Select Case doc.SelectionManager.GetSelectedObjectType3(i, -1)
            Case 1: letter = "E"
            Case 2: letter = "A"
            Case 3: letter = "V"
            Case 9: letter = "S"
            Case 22: letter = "F"
            Case 23: letter = "R"
            Case Else: letter = "?"
        End Select
3537         If Len(shown) > 0 Then shown = shown & ","
    stepLabel = currentIdentity & ": GetSelectedObjectMark"
3539         shown = shown & letter & CStr(doc.SelectionManager.GetSelectedObjectMark(i))
    Next i
3541     Err.Clear
3542     SelectionDetail = "sel=" & CStr(total) & ":" & shown
End Function

Private Function VertexText(ByVal vertex As Object) As String
    ' A vertex as (x,y,z) in millimetres; never fatal.
    Dim point As Variant
3548     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3550     point = vertex.GetPoint()
3551     If Err.Number <> 0 Or Not IsArray(point) Then
3552         Err.Clear
3553         VertexText = "?"
3554         Exit Function
    End If
3556     VertexText = "(" & NumberList(Array(point(0) * 1000#, point(1) * 1000#, point(2) * 1000#)) & ")mm"
End Function

Private Function ItemKind(ByVal target As Object) As String
    ' V when the object has a point (a vertex), E when it has a curve (an edge), else ?; never fatal.
    Dim found As Variant
3562     ItemKind = "?"
3563     On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3565     found = target.GetPoint()
3566     If Err.Number = 0 Then
3567         ItemKind = "V"
3568         Exit Function
    End If
3570     Err.Clear
    stepLabel = currentIdentity & ": GetCurve"
3572     Set found = target.GetCurve()
3573     If Err.Number = 0 Then ItemKind = "E"
3574     Err.Clear
End Function

Private Function FilletDataCounts(ByVal edge As Object) As String
    ' FilletItemsCount of throw-away variable-fillet feature filletData after each step (never AccessSelections, never CreateFeature); never fatal.
    Dim filletData As Object, item As Object, edgeArray(0) As Object, edgeList As Variant, text As String
3580     On Error Resume Next
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3582     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3583     If Err.Number <> 0 Or filletData Is Nothing Then
3584         FilletDataCounts = "items ERR " & Left$(Err.Description, 60)
3585         Err.Clear
3586         Exit Function
    End If
    stepLabel = currentIdentity & ": Initialize"
3589     text = "init=" & YesNo(filletData.Initialize(swFeatureFilletType_VariableRadius))
    stepLabel = currentIdentity & ": FilletItemsCount"
3591     text = text & " n0=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": IsMultipleRadius"
3593     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": FilletItemsCount"
3595     text = text & " n1=" & CStr(filletData.FilletItemsCount)
3596     Set edgeArray(0) = edge
3597     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3599     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3601     text = text & " n2=" & CStr(filletData.FilletItemsCount)
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3603     Set item = filletData.GetFilletItemAtIndex(0)
3604     If item Is Nothing Then
3605         text = text & " item0=none"
    Else
3607         text = text & " item0=" & ItemKind(item)
    End If
3609     If Err.Number <> 0 Then text = text & " ERR " & Left$(Err.Description, 60)
3610     Err.Clear
3611     FilletDataCounts = "items " & text
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 13 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin): the edge and its two end vertices are selected, then
    ' one of four calls. No call edits existing feature data or builds a feature from data. Everything learned goes into the probe note, which a failure keeps.
    Dim feature As Object, newest As Object, vertices(1) As Object, options As Long, vertexMark As Long, i As Long
    Dim startRadius As Double, endRadius As Double, chosen As String, beforeName As String, returnedCount As Variant, returnText As String
3619     chosen = probeCandidate
3620     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3621     options = 1 Or 64 Or 128 Or straight
3622     vertexMark = 1
3623     If chosen = "fillet3-edge-vertices-mark0" Then vertexMark = 0
3624     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius)) & " options=" & CStr(options)
3625     probeNote = ""
    stepLabel = currentIdentity & ": GetStartVertex"
3627     Set vertices(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3629     Set vertices(1) = edge.GetEndVertex()
3630     NoteAdd chosen & " v0=" & VertexText(vertices(0)) & " v1=" & VertexText(vertices(1))
3631     If chosen = "fillet3-edge-vertices-mark1" Then NoteAdd FilletDataCounts(edge)
3632     Pick edge, False, 1
3633     NoteAdd "after edge " & SelectionDetail()
3634     For i = 0 To 1
3635         Pick vertices(i), True, vertexMark
    Next i
3637     NoteAdd "before call " & SelectionDetail()
3638     beforeName = NewestName()
3639     returnText = "none"
3640     Select Case chosen
        Case "fillet3-edge-vertices-mark1", "fillet3-edge-vertices-mark0"
    stepLabel = currentIdentity & ": FeatureFillet3"
3643             Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
        Case "featurefillet-edge-vertices-mark1"
    stepLabel = currentIdentity & ": FeatureFillet"
3646             Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, radii, Empty, Empty)
        Case "modeldoc-fillet3-edge-vertices-mark1"
            ' IModelDoc2.FeatureFillet3(R1, Propagate, Ftyp, VarRadTyp, OverflowType, NRadii, Radii, UseHelpPoint, UseTangentHoldLine) -> Long.
    stepLabel = currentIdentity & ": FeatureFillet3"
3650             returnedCount = doc.FeatureFillet3(startRadius, True, 1, (straight <> 0), 0, 2, radii, False, False)
3651             returnText = CStr(returnedCount)
        Case Else
3653             Err.Raise 5, , "Unknown variable fillet candidate " & chosen
    End Select
3655     If Not feature Is Nothing Then returnText = "feature"
3656     NoteAdd "ret=" & returnText
3657     If feature Is Nothing Then
        ' A call that returns nothing may still have made the feature: the newest one decides.
3659         Set newest = NewestFeature()
3660         If Not newest Is Nothing Then
    stepLabel = currentIdentity & ": Name"
3662             If newest.Name <> beforeName And InStr(LCase$(newest.GetTypeName2()), "fillet") > 0 Then
    stepLabel = currentIdentity & ": Name"
3664                 NoteAdd "newest=" & newest.Name
3665                 Set feature = newest
            End If
        End If
    End If
3669     Set VariableFilletCandidate = feature
End Function

Private Function YesNo(ByVal value As Boolean) As String
3673     If value Then
3674         YesNo = "True"
    Else
3676         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3685     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3687     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3689     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3690     If selected Or after = before + 1 Then
3691         If Not selected Then
3692             RecordMitigation "feature-select2-false-but-selected", True, True
3693             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3695         Exit Sub
    End If
3697     If Len(byNameType) > 0 Then
3698         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3700         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3702         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3703             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3704             Exit Sub
        End If
    End If
3707     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3713     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3714     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3716         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3718         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3720         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3721         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3722         If grew = 1 Then
3723             If i > 0 Then
3724                 RecordMitigation "start-point-select-type", True, True
3725                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3727             SelectStartPoint = CStr(kinds(i))
3728             Exit Function
        End If
    Next i
3731     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3737     If candidate Is Nothing Then
3738         Set made = NewestFeature()
    Else
3740         Set made = candidate
    End If
3742     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3744     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3746     shown = made.Name
3747     For Each piece In Split(LCase$(wanted), "|")
3748         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3750     If shown = beforeName Or Not found Then
3751         stepLabel = currentIdentity & ": " & apiName
3752         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3754     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3759     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3761     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3765     If returned Then Exit Sub
3766     RecordMitigation "variable-helix-call-returned-false", False, True
3767     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3775     Set helixData = helix.GetDefinition()
3776     If helixData Is Nothing Then
3777         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3778         Exit Sub
    End If
3780     pitchCount = "n/a"
3781     If wantVariable Then
3782         pitchCount = "unreadable"
3783         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3785         pitchCount = CStr(helixData.PitchCount)
3786         If Err.Number <> 0 Then pitchCount = "unreadable"
3787         Err.Clear
3788         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3791     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3793     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3798     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3799     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3801         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3803     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3805         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3807     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3809         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3811     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3812     If wantVariable And IsNumeric(pitchCount) Then
3813         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3815     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3822     doc.ClearSelection2 True
3823     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3824     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3826     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3827     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3828     HelixReadBack made, expected, label, False, 0
3829     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 13 candidates (see VARIABLE_HELIX_CANDIDATES): the first region as a
    ' plain segment, FirstPitchAndDiameter before Insert, and Helixdef HeightAndRevolution with the sketch picked by name and a rebuild before End.
    ' Every call is guarded (never fatal) and its return goes into the probe note, with the selection state before End.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long
    Dim total As Double, returns As String, editing As String
3838     chosen = probeCandidate
3839     If Not IsVariableCandidate(chosen) Then chosen = "segments-only-height-pitch"
3840     If chosen = "height-revolution-rebuild" Then defined = swHelixDefinedBy_HeightAndRevolution Else defined = swHelixDefinedBy_HeightAndPitch
    stepLabel = currentIdentity & ": ClearSelection2"
3842     doc.ClearSelection2 True
3843     If chosen = "height-revolution-rebuild" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3845         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3847         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch """ & sketchFeature.Name & """ could not be selected by name" & SelectionSummary()
    Else
3849         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
3851     beforeName = NewestName()
3852     probeNote = ""
3853     NoteAdd chosen & ": Helixdef " & CStr(defined)
3854     If chosen = "first-pitch-before-insert" Then returns = "F=" & HelixFirstCall(regions(1), regions(2))
3855     If Len(returns) > 0 Then returns = returns & " "
3856     returns = returns & "I=" & HelixInsertCall(reverse, clockwise, defined, startAngle)
3857     If chosen = "segments-only-height-pitch" Then
        ' The first region as an ordinary segment at height 0.
3859         returns = returns & " S0=" & HelixSegmentCall(0#, regions(2), regions(1))
    ElseIf chosen <> "first-pitch-before-insert" Then
3861         returns = returns & " F=" & HelixFirstCall(regions(1), regions(2))
    End If
3863     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3864         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3865         returns = returns & " S" & CStr(i) & "=" & HelixSegmentCall(total, regions(3 * i + 2), regions(3 * i + 1))
    Next i
3867     NoteAdd returns
3868     If chosen = "height-revolution-rebuild" Then NoteAdd "rebuild=" & HelixRebuildCall()
3869     editing = "?"
3870     On Error Resume Next
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3872     If doc.SketchManager.ActiveSketch Is Nothing Then editing = "no" Else editing = "yes"
3873     Err.Clear
3874     On Error GoTo 0
3875     NoteAdd SelectionDetail() & " edit=" & editing & " newest=" & NewestName()
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3877     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3878     NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")
3879     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3880     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
3881     Set BuildVariableHelix = made
End Function

Private Function HelixReturnText(ByVal callName As String, ByVal returned As Variant, ByVal failed As Boolean) As String
    ' T / F / - (nothing) for a Boolean API return, ERR for a call that raised; a False return is noted like the old sequence did.
3886     If failed Then
3887         HelixReturnText = "ERR"
    ElseIf IsEmpty(returned) Then
3889         HelixReturnText = "-"
    ElseIf CBool(returned) Then
3891         HelixReturnText = "T"
    Else
3893         HelixReturnText = "F"
3894         NoteFalseCall callName, False
    End If
End Function

Private Function HelixInsertCall(ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal defined As Long, ByVal startAngle As Double) As String
    Dim returned As Variant, failed As Boolean
3900     On Error Resume Next
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3902     returned = doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
3903     failed = (Err.Number <> 0)
3904     Err.Clear
3905     On Error GoTo 0
3906     HelixInsertCall = HelixReturnText("InsertVariablePitchHelix", returned, failed)
End Function

Private Function HelixFirstCall(ByVal pitch As Double, ByVal diameter As Double) As String
    Dim returned As Variant, failed As Boolean
3911     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3913     returned = doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)
3914     failed = (Err.Number <> 0)
3915     Err.Clear
3916     On Error GoTo 0
3917     HelixFirstCall = HelixReturnText("AddVariablePitchHelixFirstPitchAndDiameter", returned, failed)
End Function

Private Function HelixSegmentCall(ByVal height As Double, ByVal diameter As Double, ByVal pitch As Double) As String
    Dim returned As Variant, failed As Boolean
3922     On Error Resume Next
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3924     returned = doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)
3925     failed = (Err.Number <> 0)
3926     Err.Clear
3927     On Error GoTo 0
3928     HelixSegmentCall = HelixReturnText("AddVariablePitchHelixSegment", returned, failed)
End Function

Private Function HelixRebuildCall() As String
    Dim returned As Variant, failed As Boolean
3933     On Error Resume Next
    stepLabel = currentIdentity & ": ForceRebuild3"
3935     returned = doc.ForceRebuild3(True)
3936     failed = (Err.Number <> 0)
3937     Err.Clear
3938     On Error GoTo 0
3939     HelixRebuildCall = HelixReturnText("ForceRebuild3", returned, failed)
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3944     IsVariableCandidate = (itemName = "segments-only-height-pitch" Or itemName = "first-pitch-before-insert" Or itemName = "height-revolution-rebuild")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3953     Set reference = curveFeature.GetSpecificFeature2()
3954     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3956     Set firstEdge = reference.GetFirstSegment()
3957     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3959     Set curveObject = firstEdge.GetCurve()
3960     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3962     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3964     values = curveObject.Evaluate2(startParameter, 1)
3965     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3966     first = LBound(values)
3967     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3968     For i = 0 To 2
3969         helixStart(i) = CDbl(values(first + i))
3970         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3972     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3973     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3974     For i = 0 To 2
3975         helixTangent(i) = helixTangent(i) / length
    Next i
3977     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3984     Set reference = curveFeature.GetSpecificFeature2()
3985     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3987     Set edge = reference.GetFirstSegment()
3988     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
3989     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
3991         count = reference.GetSegmentCount()
3992         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
3994             Set edge = reference.GetNextSegment()
3995             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
3998     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
4005     helixEndKnown = False
4006     On Error GoTo Unavailable
4007     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
4009     Set curveObject = lastEdge.GetCurve()
4010     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
4012     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
4014     values = curveObject.Evaluate2(endParameter, 1)
4015     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
4016     first = LBound(values)
4017     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
4018     For i = 0 To 2
4019         helixEnd(i) = CDbl(values(first + i))
4020         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
4022     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
4023     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
4024     For i = 0 To 2
4025         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
4027     helixEndKnown = True
4028     Exit Sub
Unavailable:
4030     helixEndKnown = False
4031     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
4038     Set edge = CurveEdge(curveFeature, wantEnd)
4039     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
4041         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
4044         Set vertex = edge.GetStartVertex()
    End If
4046     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4048     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4050     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4052     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4054     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4056     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
4057     If wantEnd Then
4058         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
4060         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
4068     If IsPlaneCandidate(probeCandidate) And InStr(probeCandidate, "+") > 0 Then mode = Mid$(probeCandidate, InStr(probeCandidate, "+") + 1)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4070     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4071     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4073         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4075         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
4076         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
4079         Set reference = curveFeature.GetSpecificFeature2()
4080         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
4082         count = reference.GetSegmentCount()
4083         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
4085         Set edge = reference.GetFirstSegment()
4086         For i = 1 To count
4087             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4089             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4091             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4093             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
4095             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4098         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
4099         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
4101         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
4106     IsPlaneCandidate = (itemName = "edge-start-vertex" Or itemName = "edge-start-vertex+path-segments" Or itemName = "edge-start-vertex+path-by-name" Or itemName = "curve-start-vertex" Or itemName = "edge-end-vertex" Or itemName = "origin-on-curve")
End Function

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4113     doc.SketchManager.Insert3DSketch True
4114     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
4115     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4117     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4118     EndEntity
4119     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4121     doc.SketchManager.Insert3DSketch True
4122     Set sketchFeature = NewestFeature()
4123     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4125     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4127     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4129     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4131     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4139     CurveStart curveFeature
4140     note = ""
4141     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4142     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4144     CurveEnd curveFeature
4145     chosen = probeCandidate
4146     If InStr(chosen, "+") > 0 Then chosen = Left$(chosen, InStr(chosen, "+") - 1)
4147     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4149     doc.ClearSelection2 True
4150     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4151     first = swRefPlaneReferenceConstraint_Perpendicular
4152     second = swRefPlaneReferenceConstraint_Coincident
4153     If chosen = "origin-on-curve" Then
4154         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4155         second = 0
4156         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4158         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4160         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4162         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4164     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4165     If IsPlaneCandidate(probeCandidate) Then probeNote = probeCandidate & ": " & how
4166     summary = SelectionSummary()
4167     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4169     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4170     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4171     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4176     If helixStartKnown Then
4177         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4179         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long
4187     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4189     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4190     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4191     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4192     first = LBound(matrix)
4193     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4194     If dotValue > 1# Then dotValue = 1#
4195     If dotValue < 0.000000000001 Then
4196         angle = 1.5707963267949
    Else
4198         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4200     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4202     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4205         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4206         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4207         If dotValue > 1# Then dotValue = 1#
4208         If dotValue < 0.000000000001 Then
4209             farAngle = 1.5707963267949
        Else
4211             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4213         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4215         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4216             RecordMitigation "profile-plane-through-curve-end", True, True
4217             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4218             For i = 0 To 2
4219                 helixStart(i) = helixEnd(i)
4220                 helixTangent(i) = helixEndTangent(i)
            Next i
4222             localValues = farValues
4223             angle = farAngle
4224             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4227     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4228     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4234     doc.ClearSelection2 True
4235     sketchPlane = "on_plane"
4236     Require planeFeature, "Profile plane was not built"
4237     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4239     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4241     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4246     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4247     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4248     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4255     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4257     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4259     Set centrePoint = circleSegment.GetCenterPoint2()
4260     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4262     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4264     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4266     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4268     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4270     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4271     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4273     doc.SketchAddConstraints "sgATPIERCE"
4274     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4275     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4277     doc.ClearSelection2 True
4278     Exit Sub
Skipped:
4280     reason = Err.Description
4281     On Error Resume Next
4282     RecordMitigation "pierce-relation-skipped", True, True
4283     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4284     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4286     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4290     Select Case index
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
4402     Select Case index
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
4514     Select Case index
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
4526     Select Case index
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
4638     checkFailures = ""
4639     checkReport = ""
4640     Select Case index
        Case 0
4642             ExpectVolume 6000.0#
4643             ExpectBound 0, -1, -10.0#
4644             ExpectBound 1, -1, -15.0#
4645             ExpectBound 2, -1, 0.0#
4646             ExpectBound 0, 1, 10.0#
4647             ExpectBound 1, 1, 15.0#
4648             ExpectBound 2, 1, 10.0#
        Case 1
4650             ExpectVolume 7200.0#
4651             ExpectBound 0, -1, -10.0#
4652             ExpectBound 1, -1, -15.0#
4653             ExpectBound 2, -1, 0.0#
4654             ExpectBound 0, 1, 10.0#
4655             ExpectBound 1, 1, 15.0#
4656             ExpectBound 2, 1, 12.0#
        Case 2
4658             ExpectVolume 62831.85#
4659             ExpectBound 0, -1, -30.0#
4660             ExpectBound 1, -1, -30.0#
4661             ExpectBound 2, -1, 0.0#
4662             ExpectBound 0, 1, 30.0#
4663             ExpectBound 1, 1, 30.0#
4664             ExpectBound 2, 1, 40.0#
        Case 3
4666             ExpectVolume 47123.89#
4667             ExpectBound 2, -1, 0.0#
4668             ExpectBound 2, 1, 40.0#
        Case 4
4670             ExpectVolume 5803.65#
4671             ExpectBound 0, -1, -10.0#
4672             ExpectBound 1, -1, -15.0#
4673             ExpectBound 2, -1, 0.0#
4674             ExpectBound 0, 1, 10.0#
4675             ExpectBound 1, 1, 15.0#
4676             ExpectBound 2, 1, 10.0#
        Case 5
4678             ExpectVolume 5671.7#
4679             ExpectBound 0, -1, -10.0#
4680             ExpectBound 1, -1, -15.0#
4681             ExpectBound 2, -1, 0.0#
4682             ExpectBound 0, 1, 10.0#
4683             ExpectBound 1, 1, 15.0#
4684             ExpectBound 2, 1, 10.0#
        Case 6
4686             ExpectVolume 5991.42#
4687             ExpectBound 0, -1, -10.0#
4688             ExpectBound 1, -1, -15.0#
4689             ExpectBound 2, -1, 0.0#
4690             ExpectBound 0, 1, 10.0#
4691             ExpectBound 1, 1, 15.0#
4692             ExpectBound 2, 1, 10.0#
        Case 7
4694             ExpectVolume 5980.69#
4695             ExpectBound 0, -1, -10.0#
4696             ExpectBound 1, -1, -15.0#
4697             ExpectBound 2, -1, 0.0#
4698             ExpectBound 0, 1, 10.0#
4699             ExpectBound 1, 1, 15.0#
4700             ExpectBound 2, 1, 10.0#
        Case 8
4702             ExpectVolume 5982.83#
4703             ExpectBound 0, -1, -10.0#
4704             ExpectBound 1, -1, -15.0#
4705             ExpectBound 2, -1, 0.0#
4706             ExpectBound 0, 1, 10.0#
4707             ExpectBound 1, 1, 15.0#
4708             ExpectBound 2, 1, 10.0#
        Case 9
4710             ExpectBound 0, -1, -10.0#
4711             ExpectBound 1, -1, -15.0#
4712             ExpectBound 2, -1, 0.0#
4713             ExpectBound 0, 1, 10.0#
4714             ExpectBound 1, 1, 15.0#
4715             ExpectBound 2, 1, 10.0#
        Case 10
4717             ExpectBound 0, -1, -10.0#
4718             ExpectBound 1, -1, -15.0#
4719             ExpectBound 2, -1, 0.0#
4720             ExpectBound 0, 1, 10.0#
4721             ExpectBound 1, 1, 15.0#
4722             ExpectBound 2, 1, 10.0#
        Case 11
4724             ExpectVolume 5990.0#
4725             ExpectBound 0, -1, -10.0#
4726             ExpectBound 1, -1, -15.0#
4727             ExpectBound 2, -1, 0.0#
4728             ExpectBound 0, 1, 10.0#
4729             ExpectBound 1, 1, 15.0#
4730             ExpectBound 2, 1, 10.0#
        Case 12
4732             ExpectVolume 5977.5#
4733             ExpectBound 0, -1, -10.0#
4734             ExpectBound 1, -1, -15.0#
4735             ExpectBound 2, -1, 0.0#
4736             ExpectBound 0, 1, 10.0#
4737             ExpectBound 1, 1, 15.0#
4738             ExpectBound 2, 1, 10.0#
        Case 13
4740             ExpectVolume 5980.0#
4741             ExpectBound 0, -1, -10.0#
4742             ExpectBound 1, -1, -15.0#
4743             ExpectBound 2, -1, 0.0#
4744             ExpectBound 0, 1, 10.0#
4745             ExpectBound 1, 1, 15.0#
4746             ExpectBound 2, 1, 10.0#
        Case 14
4748             ExpectVolume 5980.0#
4749             ExpectBound 0, -1, -10.0#
4750             ExpectBound 1, -1, -15.0#
4751             ExpectBound 2, -1, 0.0#
4752             ExpectBound 0, 1, 10.0#
4753             ExpectBound 1, 1, 15.0#
4754             ExpectBound 2, 1, 10.0#
        Case 15
4756             ExpectVolume 5976.91#
4757             ExpectBound 0, -1, -10.0#
4758             ExpectBound 1, -1, -15.0#
4759             ExpectBound 2, -1, 0.0#
4760             ExpectBound 0, 1, 10.0#
4761             ExpectBound 1, 1, 15.0#
4762             ExpectBound 2, 1, 10.0#
        Case 16
4764             ExpectVolume 5976.91#
4765             ExpectBound 0, -1, -10.0#
4766             ExpectBound 1, -1, -15.0#
4767             ExpectBound 2, -1, 0.0#
4768             ExpectBound 0, 1, 10.0#
4769             ExpectBound 1, 1, 15.0#
4770             ExpectBound 2, 1, 10.0#
        Case 17
4772             ExpectVolume 2098.5#
4773             ExpectBound 0, -1, -10.0#
4774             ExpectBound 1, -1, -15.0#
4775             ExpectBound 2, -1, 0.0#
4776             ExpectBound 0, 1, 10.0#
4777             ExpectBound 1, 1, 15.0#
4778             ExpectBound 2, 1, 10.0#
        Case 18
4780             ExpectVolume 2672.0#
4781             ExpectBound 0, -1, -10.0#
4782             ExpectBound 1, -1, -15.0#
4783             ExpectBound 2, -1, 0.0#
4784             ExpectBound 0, 1, 10.0#
4785             ExpectBound 1, 1, 15.0#
4786             ExpectBound 2, 1, 10.0#
        Case 19
4788             ExpectVolume 11623.01#
4789             ExpectBound 0, -1, 0.0#
4790             ExpectBound 1, -1, 0.0#
4791             ExpectBound 2, -1, 0.0#
4792             ExpectBound 0, 1, 60.0#
4793             ExpectBound 1, 1, 40.0#
4794             ExpectBound 2, 1, 5.0#
        Case 20
4796             ExpectVolume 11497.35#
4797             ExpectBound 0, -1, 0.0#
4798             ExpectBound 1, -1, 0.0#
4799             ExpectBound 2, -1, 0.0#
4800             ExpectBound 0, 1, 60.0#
4801             ExpectBound 1, 1, 40.0#
4802             ExpectBound 2, 1, 5.0#
        Case 21
4804             ExpectVolume 13288.94#
4805             ExpectBound 0, -1, -30.0#
4806             ExpectBound 1, -1, -30.0#
4807             ExpectBound 2, -1, 0.0#
4808             ExpectBound 0, 1, 30.0#
4809             ExpectBound 1, 1, 30.0#
4810             ExpectBound 2, 1, 5.0#
        Case 22
4812             ExpectVolume 13006.19#
4813             ExpectBound 0, -1, -30.0#
4814             ExpectBound 1, -1, -30.0#
4815             ExpectBound 2, -1, 0.0#
4816             ExpectBound 0, 1, 30.0#
4817             ExpectBound 1, 1, 30.0#
4818             ExpectBound 2, 1, 5.0#
        Case 23
4820             ExpectVolume 6250.0#
4821             ExpectBound 0, -1, -10.0#
4822             ExpectBound 1, -1, -20.0#
4823             ExpectBound 2, -1, 0.0#
4824             ExpectBound 0, 1, 10.0#
4825             ExpectBound 1, 1, 20.0#
4826             ExpectBound 2, 1, 10.0#
        Case 24
4828             ExpectVolume 6300.0#
4829             ExpectBound 0, -1, -10.0#
4830             ExpectBound 1, -1, -20.0#
4831             ExpectBound 2, -1, 0.0#
4832             ExpectBound 0, 1, 10.0#
4833             ExpectBound 1, 1, 20.0#
4834             ExpectBound 2, 1, 10.0#
        Case 25
4836             ExpectVolume 825.71#
        Case 26
4838             ExpectVolume 1290.17#
        Case 27
4840             ExpectBound 0, -1, -10.0#
4841             ExpectBound 1, -1, -10.0#
4842             ExpectBound 2, -1, 0.0#
4843             ExpectBound 0, 1, 10.0#
4844             ExpectBound 1, 1, 10.0#
4845             ExpectBound 2, 1, 30.0#
        Case 28
4847             ExpectBound 0, -1, -10.0#
4848             ExpectBound 1, -1, -10.0#
4849             ExpectBound 2, -1, 0.0#
4850             ExpectBound 0, 1, 10.0#
4851             ExpectBound 1, 1, 10.0#
4852             ExpectBound 2, 1, 40.0#
        Case 29
4854             ExpectVolume 6000.0#
4855             ExpectSize 0, 20.0#
4856             ExpectSize 1, 30.0#
4857             ExpectSize 2, 10.0#
        Case 30
4859             ExpectVolume 9375.0#
4860             ExpectSize 0, 25.0#
4861             ExpectSize 1, 30.0#
4862             ExpectSize 2, 12.5#
        Case 31
4864             ExpectVolume 392.7#
4865             ExpectBound 0, -1, -5.0#
4866             ExpectBound 1, -1, -5.0#
4867             ExpectBound 2, -1, 15.0#
4868             ExpectBound 0, 1, 5.0#
4869             ExpectBound 1, 1, 5.0#
4870             ExpectBound 2, 1, 20.0#
        Case 32
4872             ExpectVolume 392.7#
4873             ExpectBound 0, -1, -5.0#
4874             ExpectBound 1, -1, -5.0#
4875             ExpectBound 2, -1, 20.0#
4876             ExpectBound 0, 1, 5.0#
4877             ExpectBound 1, 1, 5.0#
4878             ExpectBound 2, 1, 25.0#
        Case 33
4880             ExpectVolume 299.43#
        Case 34
4882             ExpectVolume 318.09#
        Case 35
4884             ExpectVolume 6000.0#
4885             ExpectBound 0, -1, -10.0#
4886             ExpectBound 1, -1, -15.0#
4887             ExpectBound 2, -1, 0.0#
4888             ExpectBound 0, 1, 10.0#
4889             ExpectBound 1, 1, 15.0#
4890             ExpectBound 2, 1, 10.0#
        Case 36
4892             ExpectVolume 6000.0#
4893             ExpectBound 0, -1, -10.0#
4894             ExpectBound 1, -1, -15.0#
4895             ExpectBound 2, -1, 0.0#
4896             ExpectBound 0, 1, 10.0#
4897             ExpectBound 1, 1, 15.0#
4898             ExpectBound 2, 1, 10.0#
        Case 37
4900             ExpectVolume 392.7#
4901             ExpectSize 0, 5.0#
4902             ExpectSize 1, 5.0#
4903             ExpectSize 2, 20.0#
        Case 38
4905             ExpectVolume 12000.0#
4906             ExpectBound 0, -1, 0.0#
4907             ExpectBound 1, -1, 0.0#
4908             ExpectBound 2, -1, 0.0#
4909             ExpectBound 0, 1, 100.0#
4910             ExpectBound 1, 1, 60.0#
4911             ExpectBound 2, 1, 2.0#
4912             ExpectSheet "bend_radius", 1.0#
4913             ExpectSheet "k_factor", 0.44#
4914             ExpectSheet "thickness", 2.0#
        Case 39
4916             ExpectVolume 15000.0#
4917             ExpectBound 0, -1, 0.0#
4918             ExpectBound 1, -1, 0.0#
4919             ExpectBound 2, -1, 0.0#
4920             ExpectBound 0, 1, 100.0#
4921             ExpectBound 1, 1, 60.0#
4922             ExpectBound 2, 1, 2.5#
4923             ExpectSheet "bend_radius", 1.0#
4924             ExpectSheet "k_factor", 0.44#
4925             ExpectSheet "thickness", 2.5#
        Case 40
4927             ExpectVolume 15428.32#
4928             ExpectBound 0, -1, 0.0#
4929             ExpectBound 1, -1, 0.0#
4930             ExpectBound 2, -1, 0.0#
4931             ExpectBound 0, 1, 100.0#
4932             ExpectBound 2, 1, 20.0#
4933             ExpectSheet "bend_radius", 1.0#
4934             ExpectSheet "k_factor", 0.44#
4935             ExpectSheet "thickness", 2.0#
        Case 41
4937             ExpectVolume 16428.32#
4938             ExpectBound 0, -1, 0.0#
4939             ExpectBound 1, -1, 0.0#
4940             ExpectBound 2, -1, 0.0#
4941             ExpectBound 0, 1, 100.0#
4942             ExpectBound 2, 1, 25.0#
4943             ExpectSheet "bend_radius", 1.0#
4944             ExpectSheet "k_factor", 0.44#
4945             ExpectSheet "thickness", 2.0#
        Case 42
4947             ExpectSheet "bend_radius", 1.0#
4948             ExpectSheet "k_factor", 0.44#
4949             ExpectSheet "thickness", 2.0#
        Case 43
4951             ExpectSheet "bend_radius", 1.0#
4952             ExpectSheet "k_factor", 0.44#
4953             ExpectSheet "thickness", 2.0#
        Case 44
4955             ExpectSheet "bend_radius", 1.0#
4956             ExpectSheet "k_factor", 0.44#
4957             ExpectSheet "thickness", 2.0#
        Case 45
4959             ExpectBound 0, -1, 0.0#
4960             ExpectBound 1, -1, 0.0#
4961             ExpectBound 2, -1, 0.0#
4962             ExpectBound 0, 1, 100.0#
4963             ExpectBound 2, 1, 20.0#
4964             ExpectSheet "bend_radius", 1.0#
4965             ExpectSheet "k_factor", 0.44#
4966             ExpectSheet "thickness", 2.0#
        Case 46
4968             ExpectBound 0, -1, 0.0#
4969             ExpectBound 1, -1, 0.0#
4970             ExpectBound 2, -1, 0.0#
4971             ExpectBound 0, 1, 100.0#
4972             ExpectBound 2, 1, 20.0#
4973             ExpectSheet "bend_radius", 1.0#
4974             ExpectSheet "k_factor", 0.44#
4975             ExpectSheet "thickness", 2.0#
        Case 47
4977             ExpectVolume 15428.32#
4978             ExpectBound 0, -1, 0.0#
4979             ExpectBound 1, -1, 0.0#
4980             ExpectBound 2, -1, 0.0#
4981             ExpectBound 0, 1, 100.0#
4982             ExpectBound 2, 1, 20.0#
4983             ExpectSheet "bend_radius", 1.0#
4984             ExpectSheet "k_factor", 0.44#
4985             ExpectSheet "thickness", 2.0#
        Case 49
4987             ExpectBound 0, -1, 0.0#
4988             ExpectBound 1, -1, 0.0#
4989             ExpectBound 2, -1, 0.0#
4990             ExpectBound 2, 1, 20.0#
4991             ExpectSheet "bend_radius", 1.0#
4992             ExpectSheet "k_factor", 0.44#
4993             ExpectSheet "thickness", 2.0#
        Case 50
4995             ExpectBound 0, -1, 0.0#
4996             ExpectBound 1, -1, 0.0#
4997             ExpectBound 2, -1, 0.0#
4998             ExpectBound 2, 1, 20.0#
4999             ExpectSheet "bend_radius", 1.0#
5000             ExpectSheet "k_factor", 0.44#
5001             ExpectSheet "thickness", 2.0#
        Case 51
5003             ExpectBound 0, -1, 0.0#
5004             ExpectBound 1, -1, 0.0#
5005             ExpectBound 2, -1, 0.0#
5006             ExpectBound 2, 1, 20.0#
5007             ExpectSheet "bend_radius", 1.0#
5008             ExpectSheet "k_factor", 0.44#
5009             ExpectSheet "thickness", 2.0#
        Case 52
5011             ExpectBound 0, -1, 0.0#
5012             ExpectBound 1, -1, 0.0#
5013             ExpectBound 2, -1, 0.0#
5014             ExpectBound 2, 1, 20.0#
5015             ExpectSheet "bend_radius", 1.0#
5016             ExpectSheet "k_factor", 0.44#
5017             ExpectSheet "thickness", 2.0#
        Case 53
5019             ExpectBound 0, -1, 0.0#
5020             ExpectBound 1, -1, 0.0#
5021             ExpectBound 2, -1, 0.0#
5022             ExpectBound 2, 1, 20.0#
5023             ExpectSheet "bend_radius", 1.0#
5024             ExpectSheet "k_factor", 0.44#
5025             ExpectSheet "thickness", 2.0#
        Case 54
5027             ExpectBound 0, -1, 0.0#
5028             ExpectBound 1, -1, 0.0#
5029             ExpectBound 2, -1, 0.0#
5030             ExpectBound 2, 1, 20.0#
5031             ExpectSheet "bend_radius", 1.0#
5032             ExpectSheet "k_factor", 0.44#
5033             ExpectSheet "thickness", 2.0#
        Case 55
5035             ExpectVolume 16970.8#
5036             ExpectSheet "bend_radius", 1.0#
5037             ExpectSheet "k_factor", 0.44#
5038             ExpectSheet "thickness", 2.0#
        Case 56
5040             ExpectVolume 17027.88#
5041             ExpectSheet "bend_radius", 1.0#
5042             ExpectSheet "k_factor", 0.44#
5043             ExpectSheet "thickness", 2.0#
        Case 60
5045             ExpectVolume 16970.8#
5046             ExpectSheet "bend_radius", 1.0#
5047             ExpectSheet "k_factor", 0.44#
5048             ExpectSheet "thickness", 2.0#
        Case 61
5050             ExpectSheet "bend_radius", 1.0#
5051             ExpectSheet "k_factor", 0.44#
5052             ExpectSheet "thickness", 2.0#
        Case 62
5054             ExpectBound 0, -1, 0.0#
5055             ExpectBound 1, -1, 0.0#
5056             ExpectBound 2, -1, 0.0#
5057             ExpectBound 2, 1, 20.0#
5058             ExpectSheet "bend_radius", 1.0#
5059             ExpectSheet "k_factor", 0.44#
5060             ExpectSheet "thickness", 2.0#
        Case 63
5062             ExpectVolume 15428.32#
5063             ExpectSheet "bend_radius", 1.0#
5064             ExpectSheet "k_factor", 0.44#
5065             ExpectSheet "thickness", 2.0#
        Case 64
5067             ExpectVolume 15428.32#
5068             ExpectSheet "bend_radius", 1.0#
5069             ExpectSheet "k_factor", 0.44#
5070             ExpectSheet "thickness", 2.0#
        Case 65
5072             ExpectVolume 15428.32#
5073             ExpectSheet "bend_radius", 1.0#
5074             ExpectSheet "k_factor", 0.44#
5075             ExpectSheet "thickness", 2.0#
        Case 66
5077             ExpectVolume 15428.32#
5078             ExpectSheet "bend_radius", 1.0#
5079             ExpectSheet "k_factor", 0.44#
5080             ExpectSheet "thickness", 2.0#
        Case 67
5082             ExpectVolume 11996.14#
5083             ExpectBound 0, -1, 0.0#
5084             ExpectBound 1, -1, 0.0#
5085             ExpectBound 2, -1, 0.0#
5086             ExpectBound 0, 1, 100.0#
5087             ExpectBound 1, 1, 60.0#
5088             ExpectBound 2, 1, 2.0#
5089             ExpectSheet "bend_radius", 1.0#
5090             ExpectSheet "k_factor", 0.44#
5091             ExpectSheet "thickness", 2.0#
        Case 68
5093             ExpectVolume 11989.27#
5094             ExpectBound 0, -1, 0.0#
5095             ExpectBound 1, -1, 0.0#
5096             ExpectBound 2, -1, 0.0#
5097             ExpectBound 0, 1, 100.0#
5098             ExpectBound 1, 1, 60.0#
5099             ExpectBound 2, 1, 2.0#
5100             ExpectSheet "bend_radius", 1.0#
5101             ExpectSheet "k_factor", 0.44#
5102             ExpectSheet "thickness", 2.0#
        Case 69
5104             ExpectVolume 11984.55#
5105             ExpectBound 0, -1, 0.0#
5106             ExpectBound 1, -1, 0.0#
5107             ExpectBound 2, -1, 0.0#
5108             ExpectBound 0, 1, 100.0#
5109             ExpectBound 1, 1, 60.0#
5110             ExpectBound 2, 1, 2.0#
5111             ExpectSheet "bend_radius", 1.0#
5112             ExpectSheet "k_factor", 0.44#
5113             ExpectSheet "thickness", 2.0#
        Case 70
5115             ExpectVolume 11943.45#
5116             ExpectBound 0, -1, 0.0#
5117             ExpectBound 1, -1, 0.0#
5118             ExpectBound 2, -1, 0.0#
5119             ExpectBound 0, 1, 100.0#
5120             ExpectBound 1, 1, 60.0#
5121             ExpectBound 2, 1, 2.0#
5122             ExpectSheet "bend_radius", 1.0#
5123             ExpectSheet "k_factor", 0.44#
5124             ExpectSheet "thickness", 2.0#
        Case 71
5126             ExpectVolume 11830.35#
5127             ExpectBound 0, -1, 0.0#
5128             ExpectBound 1, -1, 0.0#
5129             ExpectBound 2, -1, 0.0#
5130             ExpectBound 0, 1, 100.0#
5131             ExpectBound 1, 1, 60.0#
5132             ExpectBound 2, 1, 2.0#
5133             ExpectSheet "bend_radius", 1.0#
5134             ExpectSheet "k_factor", 0.44#
5135             ExpectSheet "thickness", 2.0#
        Case 72
5137             ExpectVolume 11660.71#
5138             ExpectBound 0, -1, 0.0#
5139             ExpectBound 1, -1, 0.0#
5140             ExpectBound 2, -1, 0.0#
5141             ExpectBound 0, 1, 100.0#
5142             ExpectBound 1, 1, 60.0#
5143             ExpectBound 2, 1, 2.0#
5144             ExpectSheet "bend_radius", 1.0#
5145             ExpectSheet "k_factor", 0.44#
5146             ExpectSheet "thickness", 2.0#
        Case 73
5148             ExpectVolume 11660.71#
5149             ExpectBound 0, -1, 0.0#
5150             ExpectBound 1, -1, 0.0#
5151             ExpectBound 2, -1, 0.0#
5152             ExpectBound 0, 1, 100.0#
5153             ExpectBound 1, 1, 60.0#
5154             ExpectBound 2, 1, 2.0#
5155             ExpectSheet "bend_radius", 1.0#
5156             ExpectSheet "k_factor", 0.44#
5157             ExpectSheet "thickness", 2.0#
        Case 97
5159             ExpectVolume 792.06#
5160             ExpectBound 0, -1, -11.0#
5161             ExpectBound 1, -1, -0.997#
5162             ExpectBound 2, -1, -11.0#
5163             ExpectBound 0, 1, 11.0#
5164             ExpectBound 1, 1, 20.997#
5165             ExpectBound 2, 1, 11.0#
        Case 98
5167             ExpectVolume 792.06#
5168             ExpectBound 0, -1, -11.0#
5169             ExpectBound 1, -1, -20.997#
5170             ExpectBound 2, -1, -11.0#
5171             ExpectBound 0, 1, 11.0#
5172             ExpectBound 1, 1, 0.997#
5173             ExpectBound 2, 1, 11.0#
        Case 99
5175             ExpectVolume 792.06#
5176             ExpectBound 0, -1, -11.0#
5177             ExpectBound 1, -1, -0.997#
5178             ExpectBound 2, -1, -11.0#
5179             ExpectBound 0, 1, 11.0#
5180             ExpectBound 1, 1, 20.997#
5181             ExpectBound 2, 1, 11.0#
        Case 100
5183             ExpectVolume 792.06#
5184             ExpectBound 0, -1, -11.0#
5185             ExpectBound 1, -1, -0.997#
5186             ExpectBound 2, -1, -11.0#
5187             ExpectBound 0, 1, 11.0#
5188             ExpectBound 1, 1, 20.997#
5189             ExpectBound 2, 1, 11.0#
        Case 101
5191             ExpectVolume 792.06#
5192             ExpectBound 0, -1, -11.0#
5193             ExpectBound 1, -1, -0.997#
5194             ExpectBound 2, -1, -11.0#
5195             ExpectBound 0, 1, 11.0#
5196             ExpectBound 1, 1, 20.997#
5197             ExpectBound 2, 1, 11.0#
        Case 102
5199             ExpectVolume 1580.51#
5200             ExpectBound 1, -1, -1.0#
5201             ExpectBound 1, 1, 1.0#
5202             ExpectSize 0, 59.512#
5203             ExpectSize 1, 2.0#
5204             ExpectSize 2, 57.023#
        Case 103
5206             ExpectBound 1, -1, -0.997#
5207             ExpectBound 1, 1, 20.998#
5208             ExpectSize 0, 28.612#
5209             ExpectSize 1, 21.995#
5210             ExpectSize 2, 28.173#
        Case 104
5212             ExpectBound 0, -1, -11.0#
5213             ExpectBound 1, -1, -0.997#
5214             ExpectBound 2, -1, -11.0#
5215             ExpectBound 0, 1, 11.0#
5216             ExpectBound 2, 1, 11.0#
        Case 105
5218             ExpectVolume 9608.63#
5219             ExpectBound 0, -1, 0.0#
5220             ExpectBound 1, -1, 0.0#
5221             ExpectBound 2, -1, 0.0#
5222             ExpectBound 0, 1, 40.0#
5223             ExpectBound 1, 1, 30.0#
5224             ExpectBound 2, 1, 30.0#
    End Select
5226     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5230     Select Case index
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
        Case 97: CandidateCount = 6
        Case 98: CandidateCount = 6
        Case 99: CandidateCount = 6
        Case 100: CandidateCount = 6
        Case 101: CandidateCount = 6
        Case 102: CandidateCount = 6
        Case 103: CandidateCount = 6
        Case 104: CandidateCount = 3
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
5257     Select Case index
        Case 9
5259             If number = 1 Then CandidateName = "fillet3-edge-vertices-mark1"
5260             If number = 2 Then CandidateName = "featurefillet-edge-vertices-mark1"
5261             If number = 3 Then CandidateName = "fillet3-edge-vertices-mark0"
5262             If number = 4 Then CandidateName = "modeldoc-fillet3-edge-vertices-mark1"
        Case 10
5264             If number = 1 Then CandidateName = "fillet3-edge-vertices-mark1"
5265             If number = 2 Then CandidateName = "featurefillet-edge-vertices-mark1"
5266             If number = 3 Then CandidateName = "fillet3-edge-vertices-mark0"
5267             If number = 4 Then CandidateName = "modeldoc-fillet3-edge-vertices-mark1"
        Case 49
5269             If number = 1 Then CandidateName = "length-less-thickness"
5270             If number = 2 Then CandidateName = "profile-less-thickness"
5271             If number = 3 Then CandidateName = "offset-less-thickness"
5272             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5274             If number = 1 Then CandidateName = "length-less-thickness"
5275             If number = 2 Then CandidateName = "profile-less-thickness"
5276             If number = 3 Then CandidateName = "offset-less-thickness"
5277             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5279             If number = 1 Then CandidateName = "length-less-thickness"
5280             If number = 2 Then CandidateName = "profile-less-thickness"
5281             If number = 3 Then CandidateName = "offset-less-thickness"
5282             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5284             If number = 1 Then CandidateName = "length-less-thickness"
5285             If number = 2 Then CandidateName = "profile-less-thickness"
5286             If number = 3 Then CandidateName = "offset-less-thickness"
5287             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5289             If number = 1 Then CandidateName = "length-less-thickness"
5290             If number = 2 Then CandidateName = "profile-less-thickness"
5291             If number = 3 Then CandidateName = "offset-less-thickness"
5292             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5294             If number = 1 Then CandidateName = "length-less-thickness"
5295             If number = 2 Then CandidateName = "profile-less-thickness"
5296             If number = 3 Then CandidateName = "offset-less-thickness"
5297             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5299             If number = 1 Then CandidateName = "reverse-false"
5300             If number = 2 Then CandidateName = "reverse-true"
5301             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5302             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5304             If number = 1 Then CandidateName = "reverse-false"
5305             If number = 2 Then CandidateName = "reverse-true"
5306             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5307             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5309             If number = 1 Then CandidateName = "reverse-false"
5310             If number = 2 Then CandidateName = "reverse-true"
5311             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5312             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5314             If number = 1 Then CandidateName = "reverse-false"
5315             If number = 2 Then CandidateName = "reverse-true"
5316             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5317             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5319             If number = 1 Then CandidateName = "length-less-thickness"
5320             If number = 2 Then CandidateName = "profile-less-thickness"
5321             If number = 3 Then CandidateName = "offset-less-thickness"
5322             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5324             If number = 1 Then CandidateName = "edge-distance-align1"
5325             If number = 2 Then CandidateName = "edge-distance-align2"
5326             If number = 3 Then CandidateName = "face-distance-align1"
5327             If number = 4 Then CandidateName = "face-distance-align2"
5328             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5330             If number = 1 Then CandidateName = "edge-start-vertex"
5331             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5332             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5333             If number = 4 Then CandidateName = "curve-start-vertex"
5334             If number = 5 Then CandidateName = "edge-end-vertex"
5335             If number = 6 Then CandidateName = "origin-on-curve"
        Case 98
5337             If number = 1 Then CandidateName = "edge-start-vertex"
5338             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5339             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5340             If number = 4 Then CandidateName = "curve-start-vertex"
5341             If number = 5 Then CandidateName = "edge-end-vertex"
5342             If number = 6 Then CandidateName = "origin-on-curve"
        Case 99
5344             If number = 1 Then CandidateName = "edge-start-vertex"
5345             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5346             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5347             If number = 4 Then CandidateName = "curve-start-vertex"
5348             If number = 5 Then CandidateName = "edge-end-vertex"
5349             If number = 6 Then CandidateName = "origin-on-curve"
        Case 100
5351             If number = 1 Then CandidateName = "edge-start-vertex"
5352             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5353             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5354             If number = 4 Then CandidateName = "curve-start-vertex"
5355             If number = 5 Then CandidateName = "edge-end-vertex"
5356             If number = 6 Then CandidateName = "origin-on-curve"
        Case 101
5358             If number = 1 Then CandidateName = "edge-start-vertex"
5359             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5360             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5361             If number = 4 Then CandidateName = "curve-start-vertex"
5362             If number = 5 Then CandidateName = "edge-end-vertex"
5363             If number = 6 Then CandidateName = "origin-on-curve"
        Case 102
5365             If number = 1 Then CandidateName = "edge-start-vertex"
5366             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5367             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5368             If number = 4 Then CandidateName = "curve-start-vertex"
5369             If number = 5 Then CandidateName = "edge-end-vertex"
5370             If number = 6 Then CandidateName = "origin-on-curve"
        Case 103
5372             If number = 1 Then CandidateName = "edge-start-vertex"
5373             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5374             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5375             If number = 4 Then CandidateName = "curve-start-vertex"
5376             If number = 5 Then CandidateName = "edge-end-vertex"
5377             If number = 6 Then CandidateName = "origin-on-curve"
        Case 104
5379             If number = 1 Then CandidateName = "segments-only-height-pitch"
5380             If number = 2 Then CandidateName = "first-pitch-before-insert"
5381             If number = 3 Then CandidateName = "height-revolution-rebuild"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5386     Select Case index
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
5498     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5502     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5508     Select Case index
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
5584             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5585             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5587             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5588             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5590             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5591             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5593             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5594             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5596             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5597             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5599             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5600             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5602             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5603             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5605             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5606             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5608             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5609             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5611             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5612             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5614             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5615             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5617             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5618             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5620             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5621             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5623             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5624             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5626             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5627             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5629             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5630             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5632             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5633             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5635             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5636             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5638             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5639             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5641             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5642             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5644             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5645             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5647             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5648             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5650             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5651             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5662             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5667     Select Case index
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
5700     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5703     doc.ClearSelection2 True
5704     StartSketch "XY", Nothing, 0.0#
5705     p = LocalPoint(0.0#, 0.0#, 0.0#)
5706     q = p
5707     p(0) = p(0) - 0.01#
5708     p(1) = p(1) - 0.015#
5709     q(0) = q(0) + 0.01#
5710     q(1) = q(1) + 0.015#
5711     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5712     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5714     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5715     EndEntity
5716     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5717     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5718     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5720     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5722     doc.SketchManager.InsertSketch True
5723     Set feature = NewestFeature()
5724     Remember "0", feature
5725     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5728     doc.ClearSelection2 True
5729     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5731     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5733     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5734     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5742     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5745     doc.ClearSelection2 True
5746     StartSketch "XY", Nothing, 0.0#
5747     p = LocalPoint(0.0#, 0.0#, 0.0#)
5748     q = p
5749     p(0) = p(0) - 0.01#
5750     p(1) = p(1) - 0.015#
5751     q(0) = q(0) + 0.01#
5752     q(1) = q(1) + 0.015#
5753     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5754     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5756     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5757     EndEntity
5758     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5759     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5760     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5762     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5764     doc.SketchManager.InsertSketch True
5765     Set feature = NewestFeature()
5766     Remember "0", feature
5767     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5768     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5770     doc.ClearSelection2 True
5771     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5773     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5775     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5776     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5785     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5788     doc.ClearSelection2 True
5789     StartSketch "XZ", Nothing, 0.0#
5790     p = LocalPoint(0.02#, 0.0#, 0.0#)
5791     q = LocalPoint(0.03#, 0.0#, 0.04#)
5792     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5793     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5795     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5796     EndEntity
5797     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5798     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5799     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5801     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5803     doc.SketchManager.InsertSketch True
5804     Set feature = NewestFeature()
5805     Remember "0", feature
5806     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5809     doc.ClearSelection2 True
5810     Set feature = Ref("last")
5811     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5813     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5815     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5817     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5819     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5820     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5829     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5830     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5832     doc.ClearSelection2 True
5833     StartSketch "XZ", Nothing, 0.0#
5834     p = LocalPoint(0.02#, 0.0#, 0.0#)
5835     q = LocalPoint(0.03#, 0.0#, 0.04#)
5836     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5837     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5839     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5840     EndEntity
5841     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5842     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5843     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5845     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5847     doc.SketchManager.InsertSketch True
5848     Set feature = NewestFeature()
5849     Remember "0", feature
5850     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5853     doc.ClearSelection2 True
5854     Set feature = Ref("last")
5855     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5857     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5859     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5861     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5863     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5864     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5873     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5876     doc.ClearSelection2 True
5877     StartSketch "XY", Nothing, 0.0#
5878     p = LocalPoint(0.0#, 0.0#, 0.0#)
5879     q = p
5880     p(0) = p(0) - 0.01#
5881     p(1) = p(1) - 0.015#
5882     q(0) = q(0) + 0.01#
5883     q(1) = q(1) + 0.015#
5884     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5885     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5887     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5888     EndEntity
5889     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5890     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5891     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5893     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5895     doc.SketchManager.InsertSketch True
5896     Set feature = NewestFeature()
5897     Remember "0", feature
5898     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5901     doc.ClearSelection2 True
5902     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5904     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5906     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5907     Remember "1", feature
5908     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5909     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5911     doc.ClearSelection2 True
5912     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5913     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5915     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5916     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5925     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5928     doc.ClearSelection2 True
5929     StartSketch "XY", Nothing, 0.0#
5930     p = LocalPoint(0.0#, 0.0#, 0.0#)
5931     q = p
5932     p(0) = p(0) - 0.01#
5933     p(1) = p(1) - 0.015#
5934     q(0) = q(0) + 0.01#
5935     q(1) = q(1) + 0.015#
5936     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5937     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5939     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5940     EndEntity
5941     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5942     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5943     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5945     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5947     doc.SketchManager.InsertSketch True
5948     Set feature = NewestFeature()
5949     Remember "0", feature
5950     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5951     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5953     doc.ClearSelection2 True
5954     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5956     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5958     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5959     Remember "1", feature
5960     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5963     doc.ClearSelection2 True
5964     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5965     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5967     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5968     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5976     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5977     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5979     doc.ClearSelection2 True
5980     StartSketch "XY", Nothing, 0.0#
5981     p = LocalPoint(0.0#, 0.0#, 0.0#)
5982     q = p
5983     p(0) = p(0) - 0.01#
5984     p(1) = p(1) - 0.015#
5985     q(0) = q(0) + 0.01#
5986     q(1) = q(1) + 0.015#
5987     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5988     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5990     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5991     EndEntity
5992     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5993     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5994     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5996     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5998     doc.SketchManager.InsertSketch True
5999     Set feature = NewestFeature()
6000     Remember "0", feature
6001     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6002     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6004     doc.ClearSelection2 True
6005     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6007     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6009     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6010     Remember "1", feature
6011     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6014     doc.ClearSelection2 True
6015     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6017     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6018     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6019     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6027     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6030     doc.ClearSelection2 True
6031     StartSketch "XY", Nothing, 0.0#
6032     p = LocalPoint(0.0#, 0.0#, 0.0#)
6033     q = p
6034     p(0) = p(0) - 0.01#
6035     p(1) = p(1) - 0.015#
6036     q(0) = q(0) + 0.01#
6037     q(1) = q(1) + 0.015#
6038     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6039     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6041     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6042     EndEntity
6043     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6044     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6045     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6047     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6049     doc.SketchManager.InsertSketch True
6050     Set feature = NewestFeature()
6051     Remember "0", feature
6052     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6055     doc.ClearSelection2 True
6056     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6058     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6060     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6061     Remember "1", feature
6062     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
6063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6065     doc.ClearSelection2 True
6066     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6068     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6069     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6070     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6078     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6081     doc.ClearSelection2 True
6082     StartSketch "XY", Nothing, 0.0#
6083     p = LocalPoint(0.0#, 0.0#, 0.0#)
6084     q = p
6085     p(0) = p(0) - 0.01#
6086     p(1) = p(1) - 0.015#
6087     q(0) = q(0) + 0.01#
6088     q(1) = q(1) + 0.015#
6089     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6090     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6092     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6093     EndEntity
6094     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6095     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6096     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6098     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6100     doc.SketchManager.InsertSketch True
6101     Set feature = NewestFeature()
6102     Remember "0", feature
6103     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6104     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6106     doc.ClearSelection2 True
6107     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6109     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6111     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6112     Remember "1", feature
6113     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6116     doc.ClearSelection2 True
6117     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
6118     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6120     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6121     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6122     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6132     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6133     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6135     doc.ClearSelection2 True
6136     StartSketch "XY", Nothing, 0.0#
6137     p = LocalPoint(0.0#, 0.0#, 0.0#)
6138     q = p
6139     p(0) = p(0) - 0.01#
6140     p(1) = p(1) - 0.015#
6141     q(0) = q(0) + 0.01#
6142     q(1) = q(1) + 0.015#
6143     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6144     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6146     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6147     EndEntity
6148     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6149     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6150     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6152     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6154     doc.SketchManager.InsertSketch True
6155     Set feature = NewestFeature()
6156     Remember "0", feature
6157     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6160     doc.ClearSelection2 True
6161     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6163     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6165     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6166     Remember "1", feature
6167     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6170     doc.ClearSelection2 True
6171     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6172     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6173     If Not IsFilletCandidate(probeCandidate) Then
6174         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6175         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6177         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6178         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6179         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6181         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6183     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6184     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6194     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6195     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6197     doc.ClearSelection2 True
6198     StartSketch "XY", Nothing, 0.0#
6199     p = LocalPoint(0.0#, 0.0#, 0.0#)
6200     q = p
6201     p(0) = p(0) - 0.01#
6202     p(1) = p(1) - 0.015#
6203     q(0) = q(0) + 0.01#
6204     q(1) = q(1) + 0.015#
6205     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6206     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6208     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6209     EndEntity
6210     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6211     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6212     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6214     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6216     doc.SketchManager.InsertSketch True
6217     Set feature = NewestFeature()
6218     Remember "0", feature
6219     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6220     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6222     doc.ClearSelection2 True
6223     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6225     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6227     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6228     Remember "1", feature
6229     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6230     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6232     doc.ClearSelection2 True
6233     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6234     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6235     If Not IsFilletCandidate(probeCandidate) Then
6236         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6237         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6239         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6240         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6241         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6243         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6245     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6246     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6254     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6257     doc.ClearSelection2 True
6258     StartSketch "XY", Nothing, 0.0#
6259     p = LocalPoint(0.0#, 0.0#, 0.0#)
6260     q = p
6261     p(0) = p(0) - 0.01#
6262     p(1) = p(1) - 0.015#
6263     q(0) = q(0) + 0.01#
6264     q(1) = q(1) + 0.015#
6265     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6266     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6268     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6269     EndEntity
6270     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6271     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6272     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6274     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6276     doc.SketchManager.InsertSketch True
6277     Set feature = NewestFeature()
6278     Remember "0", feature
6279     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6280     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6282     doc.ClearSelection2 True
6283     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6285     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6287     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6288     Remember "1", feature
6289     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6292     doc.ClearSelection2 True
6293     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6295     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6296     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6297     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6305     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6308     doc.ClearSelection2 True
6309     StartSketch "XY", Nothing, 0.0#
6310     p = LocalPoint(0.0#, 0.0#, 0.0#)
6311     q = p
6312     p(0) = p(0) - 0.01#
6313     p(1) = p(1) - 0.015#
6314     q(0) = q(0) + 0.01#
6315     q(1) = q(1) + 0.015#
6316     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6317     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6319     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6320     EndEntity
6321     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6322     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6323     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6325     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6327     doc.SketchManager.InsertSketch True
6328     Set feature = NewestFeature()
6329     Remember "0", feature
6330     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6333     doc.ClearSelection2 True
6334     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6336     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6338     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6339     Remember "1", feature
6340     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6341     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6343     doc.ClearSelection2 True
6344     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6346     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6347     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6348     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6356     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6359     doc.ClearSelection2 True
6360     StartSketch "XY", Nothing, 0.0#
6361     p = LocalPoint(0.0#, 0.0#, 0.0#)
6362     q = p
6363     p(0) = p(0) - 0.01#
6364     p(1) = p(1) - 0.015#
6365     q(0) = q(0) + 0.01#
6366     q(1) = q(1) + 0.015#
6367     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6368     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6370     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6371     EndEntity
6372     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6373     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6374     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6376     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6378     doc.SketchManager.InsertSketch True
6379     Set feature = NewestFeature()
6380     Remember "0", feature
6381     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6384     doc.ClearSelection2 True
6385     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6387     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6389     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6390     Remember "1", feature
6391     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6392     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6394     doc.ClearSelection2 True
6395     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6396     If swMajor >= 34 Then
6397         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6399         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6402         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6404     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6405     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6413     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6416     doc.ClearSelection2 True
6417     StartSketch "XY", Nothing, 0.0#
6418     p = LocalPoint(0.0#, 0.0#, 0.0#)
6419     q = p
6420     p(0) = p(0) - 0.01#
6421     p(1) = p(1) - 0.015#
6422     q(0) = q(0) + 0.01#
6423     q(1) = q(1) + 0.015#
6424     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6425     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6427     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6428     EndEntity
6429     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6430     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6431     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6433     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6435     doc.SketchManager.InsertSketch True
6436     Set feature = NewestFeature()
6437     Remember "0", feature
6438     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6441     doc.ClearSelection2 True
6442     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6444     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6446     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6447     Remember "1", feature
6448     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6451     doc.ClearSelection2 True
6452     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6453     If swMajor >= 34 Then
6454         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6456         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6459         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6461     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6462     Remember "2", feature
End Sub

Private Sub Build15()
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
6505     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6508     doc.ClearSelection2 True
6509     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6510     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6511     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6519     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6522     doc.ClearSelection2 True
6523     StartSketch "XY", Nothing, 0.0#
6524     p = LocalPoint(0.0#, 0.0#, 0.0#)
6525     q = p
6526     p(0) = p(0) - 0.01#
6527     p(1) = p(1) - 0.015#
6528     q(0) = q(0) + 0.01#
6529     q(1) = q(1) + 0.015#
6530     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6531     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6533     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6534     EndEntity
6535     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6536     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6537     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6539     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6541     doc.SketchManager.InsertSketch True
6542     Set feature = NewestFeature()
6543     Remember "0", feature
6544     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6545     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6547     doc.ClearSelection2 True
6548     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6550     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6552     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6553     Remember "1", feature
6554     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6557     doc.ClearSelection2 True
6558     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6559     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6560     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6568     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6571     doc.ClearSelection2 True
6572     StartSketch "XY", Nothing, 0.0#
6573     p = LocalPoint(0.0#, 0.0#, 0.0#)
6574     q = p
6575     p(0) = p(0) - 0.01#
6576     p(1) = p(1) - 0.015#
6577     q(0) = q(0) + 0.01#
6578     q(1) = q(1) + 0.015#
6579     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6580     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6582     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6583     EndEntity
6584     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6585     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6586     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6588     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6590     doc.SketchManager.InsertSketch True
6591     Set feature = NewestFeature()
6592     Remember "0", feature
6593     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6594     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6596     doc.ClearSelection2 True
6597     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6599     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6601     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6602     Remember "1", feature
6603     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6606     doc.ClearSelection2 True
6607     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6609     doc.InsertFeatureShell 0.0015#, False
6610     Set feature = NewestFeature()
6611     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6613     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6614     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6622     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6623     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6625     doc.ClearSelection2 True
6626     StartSketch "XY", Nothing, 0.0#
6627     p = LocalPoint(0.0#, 0.0#, 0.0#)
6628     q = p
6629     p(0) = p(0) - 0.01#
6630     p(1) = p(1) - 0.015#
6631     q(0) = q(0) + 0.01#
6632     q(1) = q(1) + 0.015#
6633     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6634     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6636     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6637     EndEntity
6638     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6639     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6640     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6642     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6644     doc.SketchManager.InsertSketch True
6645     Set feature = NewestFeature()
6646     Remember "0", feature
6647     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6650     doc.ClearSelection2 True
6651     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6653     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6655     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6656     Remember "1", feature
6657     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6660     doc.ClearSelection2 True
6661     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6663     doc.InsertFeatureShell 0.002#, False
6664     Set feature = NewestFeature()
6665     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6667     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6668     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6679     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6682     doc.ClearSelection2 True
6683     StartSketch "XY", Nothing, 0.0#
6684     p = LocalPoint(0.0#, 0.0#, 0.0#)
6685     q = LocalPoint(0.06#, 0.04#, 0.0#)
6686     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6687     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6689     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6690     EndEntity
6691     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6692     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6693     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6695     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6697     doc.SketchManager.InsertSketch True
6698     Set feature = NewestFeature()
6699     Remember "0", feature
6700     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6703     doc.ClearSelection2 True
6704     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6706     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6708     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6709     Remember "1", feature
6710     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6713     doc.ClearSelection2 True
6714     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6715     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6717     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6718     Remember "hole", feature
6719     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6722     doc.ClearSelection2 True
6723     Set axis1 = WorldAxis(1, 0, 0)
6724     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6726     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6728     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6730     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6731     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6733     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6735     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6736     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6747     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6750     doc.ClearSelection2 True
6751     StartSketch "XY", Nothing, 0.0#
6752     p = LocalPoint(0.0#, 0.0#, 0.0#)
6753     q = LocalPoint(0.06#, 0.04#, 0.0#)
6754     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6755     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6757     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6758     EndEntity
6759     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6760     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6761     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6763     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6765     doc.SketchManager.InsertSketch True
6766     Set feature = NewestFeature()
6767     Remember "0", feature
6768     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6769     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6771     doc.ClearSelection2 True
6772     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6774     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6776     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6777     Remember "1", feature
6778     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6781     doc.ClearSelection2 True
6782     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6783     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6785     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6786     Remember "hole", feature
6787     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6790     doc.ClearSelection2 True
6791     Set axis1 = WorldAxis(1, 0, 0)
6792     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6794     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6796     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6798     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6799     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6801     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6803     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6804     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6813     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6816     doc.ClearSelection2 True
6817     StartSketch "XY", Nothing, 0.0#
6818     p = LocalPoint(0.0#, 0.0#, 0.0#)
6819     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6820     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6822     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6823     EndEntity
6824     Require segment, "Sketch entity creation failed"
6825     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6827     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6829     doc.SketchManager.InsertSketch True
6830     Set feature = NewestFeature()
6831     Remember "0", feature
6832     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6835     doc.ClearSelection2 True
6836     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6838     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6840     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6841     Remember "1", feature
6842     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6845     doc.ClearSelection2 True
6846     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6847     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6849     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6850     Remember "hole", feature
6851     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6852     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6854     doc.ClearSelection2 True
6855     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6857     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6859     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6860     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6862     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6864     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6865     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6874     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6875     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6877     doc.ClearSelection2 True
6878     StartSketch "XY", Nothing, 0.0#
6879     p = LocalPoint(0.0#, 0.0#, 0.0#)
6880     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6881     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6883     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6884     EndEntity
6885     Require segment, "Sketch entity creation failed"
6886     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6888     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6890     doc.SketchManager.InsertSketch True
6891     Set feature = NewestFeature()
6892     Remember "0", feature
6893     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6896     doc.ClearSelection2 True
6897     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6899     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6901     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6902     Remember "1", feature
6903     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6906     doc.ClearSelection2 True
6907     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6908     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6910     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6911     Remember "hole", feature
6912     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6913     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6915     doc.ClearSelection2 True
6916     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6918     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6920     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6921     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6923     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6925     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6926     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6934     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6937     doc.ClearSelection2 True
6938     StartSketch "XY", Nothing, 0.0#
6939     p = LocalPoint(0.0#, 0.0#, 0.0#)
6940     q = p
6941     p(0) = p(0) - 0.01#
6942     p(1) = p(1) - 0.015#
6943     q(0) = q(0) + 0.01#
6944     q(1) = q(1) + 0.015#
6945     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6946     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6948     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6949     EndEntity
6950     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6951     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6952     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6954     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6956     doc.SketchManager.InsertSketch True
6957     Set feature = NewestFeature()
6958     Remember "0", feature
6959     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6962     doc.ClearSelection2 True
6963     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6965     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6967     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6968     Remember "1", feature
6969     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6972     doc.ClearSelection2 True
6973     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6974     p = LocalPoint(0.0#, 0.015#, 0.005#)
6975     q = p
6976     p(0) = p(0) - 0.0025#
6977     p(1) = p(1) - 0.0025#
6978     q(0) = q(0) + 0.0025#
6979     q(1) = q(1) + 0.0025#
6980     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6981     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6983     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6984     EndEntity
6985     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6986     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6987     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6991     doc.SketchManager.InsertSketch True
6992     Set feature = NewestFeature()
6993     Remember "boss_profile", feature
6994     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6997     doc.ClearSelection2 True
6998     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7000     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7002     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7003     Remember "boss", feature
7004     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7005     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7007     doc.ClearSelection2 True
7008     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7010     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7012     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7013     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7015     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7017     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7018     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7026     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7029     doc.ClearSelection2 True
7030     StartSketch "XY", Nothing, 0.0#
7031     p = LocalPoint(0.0#, 0.0#, 0.0#)
7032     q = p
7033     p(0) = p(0) - 0.01#
7034     p(1) = p(1) - 0.015#
7035     q(0) = q(0) + 0.01#
7036     q(1) = q(1) + 0.015#
7037     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7038     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7040     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7041     EndEntity
7042     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7043     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7044     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7046     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7048     doc.SketchManager.InsertSketch True
7049     Set feature = NewestFeature()
7050     Remember "0", feature
7051     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7054     doc.ClearSelection2 True
7055     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7057     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7059     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7060     Remember "1", feature
7061     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
7062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7064     doc.ClearSelection2 True
7065     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
7066     p = LocalPoint(0.0#, 0.015#, 0.005#)
7067     q = p
7068     p(0) = p(0) - 0.003#
7069     p(1) = p(1) - 0.0025#
7070     q(0) = q(0) + 0.003#
7071     q(1) = q(1) + 0.0025#
7072     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7073     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7075     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7076     EndEntity
7077     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7078     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7079     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7081     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7083     doc.SketchManager.InsertSketch True
7084     Set feature = NewestFeature()
7085     Remember "boss_profile", feature
7086     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
7087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7089     doc.ClearSelection2 True
7090     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7092     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7094     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
7095     Remember "boss", feature
7096     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
7097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7099     doc.ClearSelection2 True
7100     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
7102     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7104     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7105     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7107     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7109     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7110     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7119     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7122     doc.ClearSelection2 True
7123     StartSketch "XY", Nothing, 0.0#
7124     p = LocalPoint(0.0#, 0.0#, 0.0#)
7125     q = LocalPoint(0.03#, 0.0#, 0.0#)
7126     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7127     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7129     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7130     EndEntity
7131     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7133     segment.ConstructionGeometry = False
7134     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7135     p = LocalPoint(0.03#, 0.0#, 0.0#)
7136     q = LocalPoint(0.04#, 0.01#, 0.0#)
7137     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7138     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7139     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7141     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7142     EndEntity
7143     Require segment, "Sketch entity creation failed"
7144     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7145     p = LocalPoint(0.04#, 0.01#, 0.0#)
7146     q = LocalPoint(0.04#, 0.03#, 0.0#)
7147     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7148     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7150     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7151     EndEntity
7152     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7154     segment.ConstructionGeometry = False
7155     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7157     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7159     doc.SketchManager.InsertSketch True
7160     Set feature = NewestFeature()
7161     Remember "path", feature
7162     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7163     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7165     doc.ClearSelection2 True
7166     StartSketch "YZ", Nothing, 0.0#
7167     p = LocalPoint(0.0#, 0.0#, 0.0#)
7168     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7169     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7171     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7172     EndEntity
7173     Require segment, "Sketch entity creation failed"
7174     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7176     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7178     doc.SketchManager.InsertSketch True
7179     Set feature = NewestFeature()
7180     Remember "profile", feature
7181     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7184     doc.ClearSelection2 True
7185     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7187     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7188     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7190     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7192     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7193     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7202     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7205     doc.ClearSelection2 True
7206     StartSketch "XY", Nothing, 0.0#
7207     p = LocalPoint(0.0#, 0.0#, 0.0#)
7208     q = LocalPoint(0.03#, 0.0#, 0.0#)
7209     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7210     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7212     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7213     EndEntity
7214     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7216     segment.ConstructionGeometry = False
7217     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7218     p = LocalPoint(0.03#, 0.0#, 0.0#)
7219     q = LocalPoint(0.04#, 0.01#, 0.0#)
7220     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7221     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7222     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7224     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7225     EndEntity
7226     Require segment, "Sketch entity creation failed"
7227     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7228     p = LocalPoint(0.04#, 0.01#, 0.0#)
7229     q = LocalPoint(0.04#, 0.03#, 0.0#)
7230     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7231     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7233     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7234     EndEntity
7235     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7237     segment.ConstructionGeometry = False
7238     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7240     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7242     doc.SketchManager.InsertSketch True
7243     Set feature = NewestFeature()
7244     Remember "path", feature
7245     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7246     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7248     doc.ClearSelection2 True
7249     StartSketch "YZ", Nothing, 0.0#
7250     p = LocalPoint(0.0#, 0.0#, 0.0#)
7251     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7252     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7254     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7255     EndEntity
7256     Require segment, "Sketch entity creation failed"
7257     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7259     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7261     doc.SketchManager.InsertSketch True
7262     Set feature = NewestFeature()
7263     Remember "profile", feature
7264     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7267     doc.ClearSelection2 True
7268     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7270     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7271     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7273     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7275     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7276     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7285     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7286     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7288     doc.ClearSelection2 True
7289     StartSketch "XY", Nothing, 0.0#
7290     p = LocalPoint(0.0#, 0.0#, 0.0#)
7291     q = p
7292     p(0) = p(0) - 0.01#
7293     p(1) = p(1) - 0.01#
7294     q(0) = q(0) + 0.01#
7295     q(1) = q(1) + 0.01#
7296     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7297     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7299     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7300     EndEntity
7301     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7302     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7303     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7305     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7307     doc.SketchManager.InsertSketch True
7308     Set feature = NewestFeature()
7309     Remember "bottom", feature
7310     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7313     doc.ClearSelection2 True
7314     StartSketch "XY", Nothing, 0.03#
7315     p = LocalPoint(0.0#, 0.0#, 0.03#)
7316     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7317     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7319     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7320     EndEntity
7321     Require segment, "Sketch entity creation failed"
7322     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7324     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7326     doc.SketchManager.InsertSketch True
7327     Set feature = NewestFeature()
7328     Remember "top", feature
7329     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7332     doc.ClearSelection2 True
7333     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7335     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7336     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7338     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7340     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7341     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7350     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7351     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7353     doc.ClearSelection2 True
7354     StartSketch "XY", Nothing, 0.0#
7355     p = LocalPoint(0.0#, 0.0#, 0.0#)
7356     q = p
7357     p(0) = p(0) - 0.01#
7358     p(1) = p(1) - 0.01#
7359     q(0) = q(0) + 0.01#
7360     q(1) = q(1) + 0.01#
7361     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7362     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7364     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7365     EndEntity
7366     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7367     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7368     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7370     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7372     doc.SketchManager.InsertSketch True
7373     Set feature = NewestFeature()
7374     Remember "bottom", feature
7375     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7378     doc.ClearSelection2 True
7379     StartSketch "XY", Nothing, 0.04#
7380     p = LocalPoint(0.0#, 0.0#, 0.04#)
7381     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7382     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7384     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7385     EndEntity
7386     Require segment, "Sketch entity creation failed"
7387     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7389     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7391     doc.SketchManager.InsertSketch True
7392     Set feature = NewestFeature()
7393     Remember "top", feature
7394     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7397     doc.ClearSelection2 True
7398     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7400     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7401     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7403     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7405     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7406     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7415     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7418     doc.ClearSelection2 True
7419     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7421     Set feature = doc.FirstFeature()
7422     Remember "0", feature
7423     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7426     doc.ClearSelection2 True
7427     StartSketch "XY", Nothing, 0.0#
7428     p = LocalPoint(0.0#, 0.0#, 0.0#)
7429     q = p
7430     p(0) = p(0) - 0.01#
7431     p(1) = p(1) - 0.015#
7432     q(0) = q(0) + 0.01#
7433     q(1) = q(1) + 0.015#
7434     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7435     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7437     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7438     EndEntity
7439     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7440     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7441     Set widthDimension = lastDimension
7442     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7444     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7446     doc.SketchManager.InsertSketch True
7447     Set feature = NewestFeature()
7448     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7449     Set widthDimension = Nothing
7450     Remember "1", feature
7451     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7454     doc.ClearSelection2 True
7455     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7457     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7459     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7460     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7462     Set display = feature.GetFirstDisplayDimension()
7463     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7465     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7466     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7475     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7478     doc.ClearSelection2 True
7479     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7481     Set feature = doc.FirstFeature()
7482     Remember "0", feature
7483     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7484     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7486     doc.ClearSelection2 True
7487     StartSketch "XY", Nothing, 0.0#
7488     p = LocalPoint(0.0#, 0.0#, 0.0#)
7489     q = p
7490     p(0) = p(0) - 0.0125#
7491     p(1) = p(1) - 0.015#
7492     q(0) = q(0) + 0.0125#
7493     q(1) = q(1) + 0.015#
7494     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7495     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7497     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7498     EndEntity
7499     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7500     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7501     Set widthDimension = lastDimension
7502     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7504     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7506     doc.SketchManager.InsertSketch True
7507     Set feature = NewestFeature()
7508     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7509     Set widthDimension = Nothing
7510     Remember "1", feature
7511     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7512     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7514     doc.ClearSelection2 True
7515     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7517     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7519     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7520     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7522     Set display = feature.GetFirstDisplayDimension()
7523     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7525     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7526     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7533     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7536     doc.ClearSelection2 True
7537     StartSketch "XY", Nothing, 0.015#
7538     p = LocalPoint(0.0#, 0.0#, 0.015#)
7539     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7540     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7542     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7543     EndEntity
7544     Require segment, "Sketch entity creation failed"
7545     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7547     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7549     doc.SketchManager.InsertSketch True
7550     Set feature = NewestFeature()
7551     Remember "0", feature
7552     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7555     doc.ClearSelection2 True
7556     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7558     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7560     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7561     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7568     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7571     doc.ClearSelection2 True
7572     StartSketch "XY", Nothing, 0.02#
7573     p = LocalPoint(0.0#, 0.0#, 0.02#)
7574     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7575     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7577     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7578     EndEntity
7579     Require segment, "Sketch entity creation failed"
7580     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7582     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7584     doc.SketchManager.InsertSketch True
7585     Set feature = NewestFeature()
7586     Remember "0", feature
7587     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7590     doc.ClearSelection2 True
7591     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7593     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7595     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7596     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7604     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7607     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7609     doc.SketchManager.Insert3DSketch True
7610     p = Array(0.0#, 0.0#, 0.0#)
7611     q = Array(0.02#, 0.0#, 0.0#)
7612     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7613     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7615     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7616     EndEntity
7617     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7619     segment.ConstructionGeometry = False
7620     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7621     p = Array(0.02#, 0.0#, 0.0#)
7622     q = Array(0.02#, 0.02#, 0.01#)
7623     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7624     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7626     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7627     EndEntity
7628     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7630     segment.ConstructionGeometry = False
7631     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7633     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7635     doc.SketchManager.Insert3DSketch True
7636     Set feature = NewestFeature()
7637     Remember "path", feature
7638     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7641     doc.ClearSelection2 True
7642     StartSketch "YZ", Nothing, 0.0#
7643     p = LocalPoint(0.0#, 0.0#, 0.0#)
7644     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7645     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7647     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7648     EndEntity
7649     Require segment, "Sketch entity creation failed"
7650     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7652     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7654     doc.SketchManager.InsertSketch True
7655     Set feature = NewestFeature()
7656     Remember "profile", feature
7657     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7660     doc.ClearSelection2 True
7661     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7663     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7664     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7666     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7668     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7669     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7677     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7678     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7680     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7682     doc.SketchManager.Insert3DSketch True
7683     p = Array(0.0#, 0.0#, 0.0#)
7684     q = Array(0.02#, 0.0#, 0.0#)
7685     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7686     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7688     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7689     EndEntity
7690     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7692     segment.ConstructionGeometry = False
7693     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7694     p = Array(0.02#, 0.0#, 0.0#)
7695     q = Array(0.02#, 0.02#, 0.015#)
7696     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7697     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7699     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7700     EndEntity
7701     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7703     segment.ConstructionGeometry = False
7704     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7706     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7708     doc.SketchManager.Insert3DSketch True
7709     Set feature = NewestFeature()
7710     Remember "path", feature
7711     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7714     doc.ClearSelection2 True
7715     StartSketch "YZ", Nothing, 0.0#
7716     p = LocalPoint(0.0#, 0.0#, 0.0#)
7717     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7718     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7720     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7721     EndEntity
7722     Require segment, "Sketch entity creation failed"
7723     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7725     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7727     doc.SketchManager.InsertSketch True
7728     Set feature = NewestFeature()
7729     Remember "profile", feature
7730     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7733     doc.ClearSelection2 True
7734     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7736     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7737     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7739     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7741     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7742     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7751     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7754     doc.ClearSelection2 True
7755     StartSketch "XY", Nothing, 0.0#
7756     p = LocalPoint(0.0#, 0.0#, 0.0#)
7757     q = p
7758     p(0) = p(0) - 0.01#
7759     p(1) = p(1) - 0.015#
7760     q(0) = q(0) + 0.01#
7761     q(1) = q(1) + 0.015#
7762     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7763     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7765     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7766     EndEntity
7767     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7768     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7769     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7771     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7773     doc.SketchManager.InsertSketch True
7774     Set feature = NewestFeature()
7775     Remember "0", feature
7776     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7777     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7779     doc.ClearSelection2 True
7780     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7782     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7784     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7785     Remember "1", feature
7786     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7789     doc.ClearSelection2 True
7790     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7792     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7794     doc.GraphicsRedraw2
7795     Set feature = lastFeature
7796     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7805     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7808     doc.ClearSelection2 True
7809     StartSketch "XY", Nothing, 0.0#
7810     p = LocalPoint(0.0#, 0.0#, 0.0#)
7811     q = p
7812     p(0) = p(0) - 0.01#
7813     p(1) = p(1) - 0.015#
7814     q(0) = q(0) + 0.01#
7815     q(1) = q(1) + 0.015#
7816     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7817     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7819     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7820     EndEntity
7821     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7822     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7823     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7825     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7827     doc.SketchManager.InsertSketch True
7828     Set feature = NewestFeature()
7829     Remember "0", feature
7830     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7833     doc.ClearSelection2 True
7834     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7836     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7838     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7839     Remember "1", feature
7840     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7843     doc.ClearSelection2 True
7844     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7846     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7848     doc.GraphicsRedraw2
7849     Set feature = lastFeature
7850     Remember "2", feature
7851     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7852     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7854     doc.ClearSelection2 True
7855     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7857     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7859     doc.GraphicsRedraw2
7860     Set feature = lastFeature
7861     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7868     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7871     doc.ClearSelection2 True
7872     StartSketch "XY", Nothing, 0.0#
7873     p = LocalPoint(0.0#, 0.0#, 0.0#)
7874     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7875     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7877     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7878     EndEntity
7879     Require segment, "Sketch entity creation failed"
7880     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7882     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7884     doc.SketchManager.InsertSketch True
7885     Set feature = NewestFeature()
7886     Remember "0", feature
7887     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7890     doc.ClearSelection2 True
7891     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7893     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7895     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7896     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7904     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7907     doc.ClearSelection2 True
7908     StartSketch "XY", Nothing, 0.0#
7909     p = LocalPoint(0.0#, 0.0#, 0.0#)
7910     q = LocalPoint(0.1#, 0.06#, 0.0#)
7911     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7912     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7914     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7915     EndEntity
7916     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7917     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7918     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7920     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7922     doc.SketchManager.InsertSketch True
7923     Set feature = NewestFeature()
7924     Remember "0", feature
7925     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7928     doc.ClearSelection2 True
7929     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7930     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7938     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7941     doc.ClearSelection2 True
7942     StartSketch "XY", Nothing, 0.0#
7943     p = LocalPoint(0.0#, 0.0#, 0.0#)
7944     q = LocalPoint(0.1#, 0.06#, 0.0#)
7945     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7946     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7948     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7949     EndEntity
7950     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7951     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7952     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7954     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7956     doc.SketchManager.InsertSketch True
7957     Set feature = NewestFeature()
7958     Remember "0", feature
7959     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7962     doc.ClearSelection2 True
7963     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7964     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7973     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7976     doc.ClearSelection2 True
7977     StartSketch "XY", Nothing, 0.0#
7978     p = LocalPoint(0.0#, 0.0#, 0.0#)
7979     q = LocalPoint(0.1#, 0.06#, 0.0#)
7980     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7981     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7983     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7984     EndEntity
7985     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7986     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7987     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7991     doc.SketchManager.InsertSketch True
7992     Set feature = NewestFeature()
7993     Remember "0", feature
7994     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7997     doc.ClearSelection2 True
7998     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7999     Remember "1", feature
8000     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8003     doc.ClearSelection2 True
8004     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8005     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8006     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8015     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8018     doc.ClearSelection2 True
8019     StartSketch "XY", Nothing, 0.0#
8020     p = LocalPoint(0.0#, 0.0#, 0.0#)
8021     q = LocalPoint(0.1#, 0.06#, 0.0#)
8022     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8023     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8025     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8026     EndEntity
8027     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8028     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8029     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8031     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8033     doc.SketchManager.InsertSketch True
8034     Set feature = NewestFeature()
8035     Remember "0", feature
8036     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8039     doc.ClearSelection2 True
8040     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8041     Remember "1", feature
8042     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8045     doc.ClearSelection2 True
8046     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8047     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8048     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8057     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8060     doc.ClearSelection2 True
8061     StartSketch "XY", Nothing, 0.0#
8062     p = LocalPoint(0.0#, 0.0#, 0.0#)
8063     q = LocalPoint(0.1#, 0.06#, 0.0#)
8064     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8065     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8067     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8068     EndEntity
8069     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8070     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8071     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8073     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8075     doc.SketchManager.InsertSketch True
8076     Set feature = NewestFeature()
8077     Remember "0", feature
8078     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8081     doc.ClearSelection2 True
8082     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8083     Remember "1", feature
8084     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8085     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8087     doc.ClearSelection2 True
8088     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8089     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8090     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8099     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8102     doc.ClearSelection2 True
8103     StartSketch "XY", Nothing, 0.0#
8104     p = LocalPoint(0.0#, 0.0#, 0.0#)
8105     q = LocalPoint(0.1#, 0.06#, 0.0#)
8106     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8107     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8109     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8110     EndEntity
8111     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8112     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8113     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8115     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8117     doc.SketchManager.InsertSketch True
8118     Set feature = NewestFeature()
8119     Remember "0", feature
8120     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8123     doc.ClearSelection2 True
8124     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8125     Remember "1", feature
8126     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8129     doc.ClearSelection2 True
8130     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8131     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8132     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8141     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8144     doc.ClearSelection2 True
8145     StartSketch "XY", Nothing, 0.0#
8146     p = LocalPoint(0.0#, 0.0#, 0.0#)
8147     q = LocalPoint(0.1#, 0.06#, 0.0#)
8148     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8149     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8151     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8152     EndEntity
8153     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8154     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8155     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8157     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8159     doc.SketchManager.InsertSketch True
8160     Set feature = NewestFeature()
8161     Remember "0", feature
8162     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8163     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8165     doc.ClearSelection2 True
8166     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8167     Remember "1", feature
8168     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8171     doc.ClearSelection2 True
8172     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8173     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
8174     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8184     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8187     doc.ClearSelection2 True
8188     StartSketch "XY", Nothing, 0.0#
8189     p = LocalPoint(0.0#, 0.0#, 0.0#)
8190     q = LocalPoint(0.1#, 0.06#, 0.0#)
8191     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8192     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8194     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8195     EndEntity
8196     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8197     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8198     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8202     doc.SketchManager.InsertSketch True
8203     Set feature = NewestFeature()
8204     Remember "0", feature
8205     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8208     doc.ClearSelection2 True
8209     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8210     Remember "1", feature
8211     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8214     doc.ClearSelection2 True
8215     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8216     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8217     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8218     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8228     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8231     doc.ClearSelection2 True
8232     StartSketch "XY", Nothing, 0.0#
8233     p = LocalPoint(0.0#, 0.0#, 0.0#)
8234     q = LocalPoint(0.1#, 0.06#, 0.0#)
8235     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8236     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8238     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8239     EndEntity
8240     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8241     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8242     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8244     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8246     doc.SketchManager.InsertSketch True
8247     Set feature = NewestFeature()
8248     Remember "0", feature
8249     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8250     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8252     doc.ClearSelection2 True
8253     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8254     Remember "1", feature
8255     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8258     doc.ClearSelection2 True
8259     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8260     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8261     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8262     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8271     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8274     doc.ClearSelection2 True
8275     StartSketch "XY", Nothing, 0.0#
8276     p = LocalPoint(0.0#, 0.0#, 0.0#)
8277     q = LocalPoint(0.1#, 0.06#, 0.0#)
8278     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8279     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8281     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8282     EndEntity
8283     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8284     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8285     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8287     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8289     doc.SketchManager.InsertSketch True
8290     Set feature = NewestFeature()
8291     Remember "0", feature
8292     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8293     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8295     doc.ClearSelection2 True
8296     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8297     Remember "1", feature
8298     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8299     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8301     doc.ClearSelection2 True
8302     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8303     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8304     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8317     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8320     doc.ClearSelection2 True
8321     StartSketch "XY", Nothing, 0.0#
8322     p = LocalPoint(0.0#, 0.0#, 0.0#)
8323     q = LocalPoint(0.1#, 0.06#, 0.0#)
8324     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8325     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8327     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8328     EndEntity
8329     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8330     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8331     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8333     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8335     doc.SketchManager.InsertSketch True
8336     Set feature = NewestFeature()
8337     Remember "0", feature
8338     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8339     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8341     doc.ClearSelection2 True
8342     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8343     Remember "1", feature
8344     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8347     doc.ClearSelection2 True
8348     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8349     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8350     Set flangeEdges(0) = segment
8351     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8352     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8353     Set flangeEdges(1) = segment
8354     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8355     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8356     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8357     Remember "2", feature
End Sub

Private Sub Build50()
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
8393     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8396     doc.ClearSelection2 True
8397     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8398     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8399     Set flangeEdges(0) = segment
8400     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8401     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8402     Set flangeEdges(1) = segment
8403     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8404     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8405     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8406     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8415     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8418     doc.ClearSelection2 True
8419     StartSketch "XY", Nothing, 0.0#
8420     p = LocalPoint(0.0#, 0.0#, 0.0#)
8421     q = LocalPoint(0.1#, 0.06#, 0.0#)
8422     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8423     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8425     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8426     EndEntity
8427     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8428     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8429     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8431     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8433     doc.SketchManager.InsertSketch True
8434     Set feature = NewestFeature()
8435     Remember "0", feature
8436     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8439     doc.ClearSelection2 True
8440     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8441     Remember "1", feature
8442     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8445     doc.ClearSelection2 True
8446     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8447     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8448     Set flangeEdges(0) = segment
8449     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8450     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8451     Set flangeEdges(1) = segment
8452     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8453     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8454     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8455     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8464     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8465     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8467     doc.ClearSelection2 True
8468     StartSketch "XY", Nothing, 0.0#
8469     p = LocalPoint(0.0#, 0.0#, 0.0#)
8470     q = LocalPoint(0.1#, 0.06#, 0.0#)
8471     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8472     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8474     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8475     EndEntity
8476     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8477     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8478     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8480     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8482     doc.SketchManager.InsertSketch True
8483     Set feature = NewestFeature()
8484     Remember "0", feature
8485     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8488     doc.ClearSelection2 True
8489     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8490     Remember "1", feature
8491     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8494     doc.ClearSelection2 True
8495     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8496     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8497     Set flangeEdges(0) = segment
8498     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8499     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8500     Set flangeEdges(1) = segment
8501     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8502     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8503     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8504     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8513     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8516     doc.ClearSelection2 True
8517     StartSketch "XY", Nothing, 0.0#
8518     p = LocalPoint(0.0#, 0.0#, 0.0#)
8519     q = LocalPoint(0.1#, 0.06#, 0.0#)
8520     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8521     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8523     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8524     EndEntity
8525     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8526     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8527     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8529     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8531     doc.SketchManager.InsertSketch True
8532     Set feature = NewestFeature()
8533     Remember "0", feature
8534     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8537     doc.ClearSelection2 True
8538     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8539     Remember "1", feature
8540     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8543     doc.ClearSelection2 True
8544     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8545     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8546     Set flangeEdges(0) = segment
8547     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8548     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8549     Set flangeEdges(1) = segment
8550     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8551     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8552     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8553     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8562     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8565     doc.ClearSelection2 True
8566     StartSketch "XY", Nothing, 0.0#
8567     p = LocalPoint(0.0#, 0.0#, 0.0#)
8568     q = LocalPoint(0.1#, 0.06#, 0.0#)
8569     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8570     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8572     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8573     EndEntity
8574     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8575     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8576     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8578     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8580     doc.SketchManager.InsertSketch True
8581     Set feature = NewestFeature()
8582     Remember "0", feature
8583     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8586     doc.ClearSelection2 True
8587     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8588     Remember "1", feature
8589     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8592     doc.ClearSelection2 True
8593     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8594     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8595     Set flangeEdges(0) = segment
8596     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8597     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8598     Set flangeEdges(1) = segment
8599     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8600     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8601     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8602     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8611     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8614     doc.ClearSelection2 True
8615     StartSketch "XY", Nothing, 0.0#
8616     p = LocalPoint(0.0#, 0.0#, 0.0#)
8617     q = LocalPoint(0.1#, 0.06#, 0.0#)
8618     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8619     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8621     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8622     EndEntity
8623     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8624     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8625     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8627     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8629     doc.SketchManager.InsertSketch True
8630     Set feature = NewestFeature()
8631     Remember "0", feature
8632     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8633     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8635     doc.ClearSelection2 True
8636     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8637     Remember "1", feature
8638     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8641     doc.ClearSelection2 True
8642     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8643     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8644     Remember "2", feature
8645     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8648     doc.ClearSelection2 True
8649     p = Array(0.05#, 0.06#, 0.022#)
8650     p(2) = FlangeTop(p(2), 2, 1)
8651     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8652     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8661     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8664     doc.ClearSelection2 True
8665     StartSketch "XY", Nothing, 0.0#
8666     p = LocalPoint(0.0#, 0.0#, 0.0#)
8667     q = LocalPoint(0.1#, 0.06#, 0.0#)
8668     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8669     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8671     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8672     EndEntity
8673     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8674     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8675     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8677     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8679     doc.SketchManager.InsertSketch True
8680     Set feature = NewestFeature()
8681     Remember "0", feature
8682     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8685     doc.ClearSelection2 True
8686     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8687     Remember "1", feature
8688     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8691     doc.ClearSelection2 True
8692     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8693     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8694     Remember "2", feature
8695     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8698     doc.ClearSelection2 True
8699     p = Array(0.05#, 0.06#, 0.022#)
8700     p(2) = FlangeTop(p(2), 2, 1)
8701     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8702     Remember "3", feature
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
8757     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8760     doc.ClearSelection2 True
8761     p = Array(0.05#, 0.06#, 0.022#)
8762     p(2) = FlangeTop(p(2), 2, 1)
8763     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8764     Remember "3", feature
End Sub

Private Sub Build61()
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
8807     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8810     doc.ClearSelection2 True
8811     p = Array(0.05#, 0.06#, 0.022#)
8812     p(2) = FlangeTop(p(2), 2, 1)
8813     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8814     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8823     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8826     doc.ClearSelection2 True
8827     StartSketch "XY", Nothing, 0.0#
8828     p = LocalPoint(0.0#, 0.0#, 0.0#)
8829     q = LocalPoint(0.1#, 0.06#, 0.0#)
8830     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8831     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8833     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8834     EndEntity
8835     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8836     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8837     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8839     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8841     doc.SketchManager.InsertSketch True
8842     Set feature = NewestFeature()
8843     Remember "0", feature
8844     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8845     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8847     doc.ClearSelection2 True
8848     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8849     Remember "1", feature
8850     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8853     doc.ClearSelection2 True
8854     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8855     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8856     Set flangeEdges(0) = segment
8857     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8858     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8859     Set flangeEdges(1) = segment
8860     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8861     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8862     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8863     Remember "2", feature
8864     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8867     doc.ClearSelection2 True
8868     Set feature = FoldedFlatPattern()
8869     Remember "3", feature
End Sub

Private Sub Build63()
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
8905     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8908     doc.ClearSelection2 True
8909     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8910     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8911     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8920     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8923     doc.ClearSelection2 True
8924     StartSketch "XY", Nothing, 0.0#
8925     p = LocalPoint(0.0#, 0.0#, 0.0#)
8926     q = LocalPoint(0.1#, 0.06#, 0.0#)
8927     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8928     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8930     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8931     EndEntity
8932     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8933     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8934     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8936     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8938     doc.SketchManager.InsertSketch True
8939     Set feature = NewestFeature()
8940     Remember "0", feature
8941     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8944     doc.ClearSelection2 True
8945     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8946     Remember "1", feature
8947     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8950     doc.ClearSelection2 True
8951     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8952     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8953     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8962     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8965     doc.ClearSelection2 True
8966     StartSketch "XY", Nothing, 0.0#
8967     p = LocalPoint(0.0#, 0.0#, 0.0#)
8968     q = LocalPoint(0.1#, 0.06#, 0.0#)
8969     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8970     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8972     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8973     EndEntity
8974     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8975     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8976     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8978     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8980     doc.SketchManager.InsertSketch True
8981     Set feature = NewestFeature()
8982     Remember "0", feature
8983     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8984     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8986     doc.ClearSelection2 True
8987     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8988     Remember "1", feature
8989     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8992     doc.ClearSelection2 True
8993     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8994     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8995     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9004     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9005     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9007     doc.ClearSelection2 True
9008     StartSketch "XY", Nothing, 0.0#
9009     p = LocalPoint(0.0#, 0.0#, 0.0#)
9010     q = LocalPoint(0.1#, 0.06#, 0.0#)
9011     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9012     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9014     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9015     EndEntity
9016     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9017     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9018     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9020     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9022     doc.SketchManager.InsertSketch True
9023     Set feature = NewestFeature()
9024     Remember "0", feature
9025     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9028     doc.ClearSelection2 True
9029     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9030     Remember "1", feature
9031     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9032     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9034     doc.ClearSelection2 True
9035     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
9036     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
9037     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9045     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9048     doc.ClearSelection2 True
9049     StartSketch "XY", Nothing, 0.0#
9050     p = LocalPoint(0.0#, 0.0#, 0.0#)
9051     q = LocalPoint(0.1#, 0.06#, 0.0#)
9052     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9053     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9055     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9056     EndEntity
9057     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9058     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9059     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9061     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9063     doc.SketchManager.InsertSketch True
9064     Set feature = NewestFeature()
9065     Remember "0", feature
9066     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9069     doc.ClearSelection2 True
9070     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9071     Remember "1", feature
9072     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9075     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9077     doc.ClearSelection2 True
9078     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9079     Set feature = BreakCornerFeature(0.003#)
9080     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9088     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9091     doc.ClearSelection2 True
9092     StartSketch "XY", Nothing, 0.0#
9093     p = LocalPoint(0.0#, 0.0#, 0.0#)
9094     q = LocalPoint(0.1#, 0.06#, 0.0#)
9095     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9096     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9098     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9099     EndEntity
9100     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9101     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9102     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9104     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9106     doc.SketchManager.InsertSketch True
9107     Set feature = NewestFeature()
9108     Remember "0", feature
9109     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9112     doc.ClearSelection2 True
9113     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9114     Remember "1", feature
9115     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9118     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9120     doc.ClearSelection2 True
9121     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9122     Set feature = BreakCornerFeature(0.005#)
9123     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9131     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9132     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9134     doc.ClearSelection2 True
9135     StartSketch "XY", Nothing, 0.0#
9136     p = LocalPoint(0.0#, 0.0#, 0.0#)
9137     q = LocalPoint(0.1#, 0.06#, 0.0#)
9138     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9139     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9141     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9142     EndEntity
9143     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9144     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9145     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9147     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9149     doc.SketchManager.InsertSketch True
9150     Set feature = NewestFeature()
9151     Remember "0", feature
9152     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9153     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9155     doc.ClearSelection2 True
9156     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9157     Remember "1", feature
9158     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9159     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9161     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9163     doc.ClearSelection2 True
9164     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9165     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9166     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9167     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9168     Set feature = BreakCornerFeature(0.003#)
9169     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9178     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9179     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9181     doc.ClearSelection2 True
9182     StartSketch "XY", Nothing, 0.0#
9183     p = LocalPoint(0.0#, 0.0#, 0.0#)
9184     q = LocalPoint(0.1#, 0.06#, 0.0#)
9185     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9186     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9188     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9189     EndEntity
9190     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9191     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9192     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9194     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9196     doc.SketchManager.InsertSketch True
9197     Set feature = NewestFeature()
9198     Remember "0", feature
9199     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9202     doc.ClearSelection2 True
9203     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9204     Remember "1", feature
9205     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9208     doc.ClearSelection2 True
9209     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9210     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9212     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9213     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9224     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9227     doc.ClearSelection2 True
9228     StartSketch "XY", Nothing, 0.0#
9229     p = LocalPoint(0.0#, 0.0#, 0.0#)
9230     q = LocalPoint(0.1#, 0.06#, 0.0#)
9231     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9232     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9234     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9235     EndEntity
9236     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9237     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9238     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9240     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9242     doc.SketchManager.InsertSketch True
9243     Set feature = NewestFeature()
9244     Remember "0", feature
9245     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9246     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9248     doc.ClearSelection2 True
9249     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9250     Remember "1", feature
9251     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9252     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9254     doc.ClearSelection2 True
9255     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9256     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9258     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9259     Remember "hole", feature
9260     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9263     doc.ClearSelection2 True
9264     Set axis1 = WorldAxis(1, 0, 0)
9265     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9267     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9269     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9271     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9272     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9274     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9276     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9277     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9288     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9291     doc.ClearSelection2 True
9292     StartSketch "XY", Nothing, 0.0#
9293     p = LocalPoint(0.0#, 0.0#, 0.0#)
9294     q = LocalPoint(0.1#, 0.06#, 0.0#)
9295     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9296     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9298     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9299     EndEntity
9300     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9301     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9302     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9304     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9306     doc.SketchManager.InsertSketch True
9307     Set feature = NewestFeature()
9308     Remember "0", feature
9309     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9312     doc.ClearSelection2 True
9313     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9314     Remember "1", feature
9315     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9318     doc.ClearSelection2 True
9319     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9320     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9322     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9323     Remember "hole", feature
9324     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9327     doc.ClearSelection2 True
9328     Set axis1 = WorldAxis(1, 0, 0)
9329     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9331     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9333     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9335     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9336     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9338     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9340     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9341     Remember "pattern", feature
9342     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9345     doc.ClearSelection2 True
9346     Set feature = ReferencePlane("YZ", 0.05#)
9347     Remember "4", feature
9348     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9349     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9351     doc.ClearSelection2 True
9352     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9354     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9356     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9357     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9359     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9360     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9362     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9364     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9365     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9376     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9379     doc.ClearSelection2 True
9380     StartSketch "XY", Nothing, 0.0#
9381     p = LocalPoint(0.0#, 0.0#, 0.0#)
9382     q = LocalPoint(0.1#, 0.06#, 0.0#)
9383     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9384     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9386     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9387     EndEntity
9388     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9389     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9390     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9392     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9394     doc.SketchManager.InsertSketch True
9395     Set feature = NewestFeature()
9396     Remember "0", feature
9397     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9400     doc.ClearSelection2 True
9401     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9402     Remember "1", feature
9403     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9404     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9406     doc.ClearSelection2 True
9407     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9408     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9410     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9411     Remember "hole", feature
9412     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9415     doc.ClearSelection2 True
9416     Set axis1 = WorldAxis(1, 0, 0)
9417     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9419     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9421     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9423     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9424     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9426     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9428     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9429     Remember "pattern", feature
9430     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9431     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9433     doc.ClearSelection2 True
9434     Set feature = ReferencePlane("YZ", 0.05#)
9435     Remember "4", feature
9436     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9439     doc.ClearSelection2 True
9440     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9442     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9444     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9445     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9447     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9448     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9450     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9452     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9453     Remember "5", feature
9454     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9455     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9457     doc.ClearSelection2 True
9458     Set feature = FoldedFlatPattern()
9459     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9465     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9466     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9468     doc.ClearSelection2 True
9469     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9470     Set feature = InsertComponent("P01a", "block", transform, True)
9471     Remember "0", feature
9472     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9475     doc.ClearSelection2 True
9476     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9477     Set feature = InsertComponent("P02a", "ring", transform, False)
9478     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9484     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9487     doc.ClearSelection2 True
9488     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9489     Set feature = InsertComponent("P01a", "block", transform, True)
9490     Remember "0", feature
9491     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9494     doc.ClearSelection2 True
9495     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9496     Set feature = InsertComponent("P02a", "ring", transform, False)
9497     Remember "1", feature
9498     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9501     doc.ClearSelection2 True
9502     Set feature = components("block")
9503     Ground feature, False
9504     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9510     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9513     doc.ClearSelection2 True
9514     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9515     Set feature = InsertComponent("P01a", "block", transform, True)
9516     Remember "0", feature
9517     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9518     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9520     doc.ClearSelection2 True
9521     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9522     Set feature = InsertComponent("P02a", "ring", transform, False)
9523     Remember "1", feature
9524     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9525     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9527     doc.ClearSelection2 True
9528     Set feature = components("ring")
9529     Ground feature, True
9530     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9536     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9539     doc.ClearSelection2 True
9540     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9541     Set feature = InsertComponent("P01a", "block", transform, True)
9542     Remember "0", feature
9543     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9546     doc.ClearSelection2 True
9547     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9548     Set feature = InsertComponent("P02a", "ring", transform, False)
9549     Remember "1", feature
9550     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9553     doc.ClearSelection2 True
9554     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9556     feature.Visible = 0
9557     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9563     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9564     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9566     doc.ClearSelection2 True
9567     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9568     Set feature = InsertComponent("P01a", "block", transform, True)
9569     Remember "0", feature
9570     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9573     doc.ClearSelection2 True
9574     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9575     Set feature = InsertComponent("P02a", "ring", transform, False)
9576     Remember "1", feature
9577     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9580     doc.ClearSelection2 True
9581     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9583     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9584     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9590     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9591     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9593     doc.ClearSelection2 True
9594     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9595     Set feature = InsertComponent("P01a", "block", transform, True)
9596     Remember "0", feature
9597     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9600     doc.ClearSelection2 True
9601     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9602     Set feature = InsertComponent("P02a", "ring", transform, False)
9603     Remember "1", feature
9604     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9607     doc.ClearSelection2 True
9608     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9610     doc.ClearSelection2 True
9611     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9612     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9613     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9614     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9620     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9623     doc.ClearSelection2 True
9624     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9625     Set feature = InsertComponent("P01a", "block", transform, True)
9626     Remember "0", feature
9627     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9630     doc.ClearSelection2 True
9631     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9632     Set feature = InsertComponent("P02a", "ring", transform, False)
9633     Remember "1", feature
9634     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9637     doc.ClearSelection2 True
9638     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9640     doc.ClearSelection2 True
9641     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9642     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9643     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9644     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
9650     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9653     doc.ClearSelection2 True
9654     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9655     Set feature = InsertComponent("P01a", "block", transform, True)
9656     Remember "0", feature
9657     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9660     doc.ClearSelection2 True
9661     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9662     Set feature = InsertComponent("P02a", "ring", transform, False)
9663     Remember "1", feature
9664     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9667     doc.ClearSelection2 True
9668     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9670     doc.ClearSelection2 True
9671     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9672     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9673     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9674     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
9680     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9683     doc.ClearSelection2 True
9684     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9685     Set feature = InsertComponent("P01a", "block", transform, True)
9686     Remember "0", feature
9687     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9690     doc.ClearSelection2 True
9691     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9692     Set feature = InsertComponent("P02a", "ring", transform, False)
9693     Remember "1", feature
9694     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9697     doc.ClearSelection2 True
9698     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9700     doc.ClearSelection2 True
9701     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9702     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9703     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9704     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
9710     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9713     doc.ClearSelection2 True
9714     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9715     Set feature = InsertComponent("P01a", "block", transform, True)
9716     Remember "0", feature
9717     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9720     doc.ClearSelection2 True
9721     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9722     Set feature = InsertComponent("P02a", "ring", transform, False)
9723     Remember "1", feature
9724     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9727     doc.ClearSelection2 True
9728     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9730     doc.ClearSelection2 True
9731     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9732     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9733     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
9734     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
9740     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9743     doc.ClearSelection2 True
9744     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9745     Set feature = InsertComponent("P01a", "block", transform, True)
9746     Remember "0", feature
9747     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9750     doc.ClearSelection2 True
9751     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9752     Set feature = InsertComponent("P02a", "ring", transform, False)
9753     Remember "1", feature
9754     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9755     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9757     doc.ClearSelection2 True
9758     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9760     doc.ClearSelection2 True
9761     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9762     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9763     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9764     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9770     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9773     doc.ClearSelection2 True
9774     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9775     Set feature = InsertComponent("P03a", "P03a", transform, True)
9776     Remember "0", feature
9777     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9778     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9780     doc.ClearSelection2 True
9781     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9782     Set feature = InsertComponent("P16a", "P16a", transform, False)
9783     Remember "1", feature
9784     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9787     doc.ClearSelection2 True
9788     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9790     doc.ClearSelection2 True
9791     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9792     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9793     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9794     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9796     doc.ClearSelection2 True
9797     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9798     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9799     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9800     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9806     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9809     doc.ClearSelection2 True
9810     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9811     Set feature = InsertComponent("P03a", "P03a", transform, True)
9812     Remember "0", feature
9813     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9816     doc.ClearSelection2 True
9817     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9818     Set feature = InsertComponent("P16a", "P16a", transform, False)
9819     Remember "1", feature
9820     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9823     doc.ClearSelection2 True
9824     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9826     doc.ClearSelection2 True
9827     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9828     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9829     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9830     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9832     doc.ClearSelection2 True
9833     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9834     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9835     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9836     Remember "2", feature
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
9848     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9851     doc.ClearSelection2 True
9852     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9853     Set feature = InsertComponent("P01a", "P01a", transform, True)
9854     Remember "0", feature
9855     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9858     doc.ClearSelection2 True
9859     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9860     Set feature = InsertComponent("P16a", "P16a", transform, False)
9861     Remember "1", feature
9862     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9865     doc.ClearSelection2 True
9866     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9867     tangentTry = 0
9868     tangentAlign = 1
9869     tangentLog = ""
9870     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9872         doc.ClearSelection2 True
9873         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9874         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9875         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9876         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9877         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9878         If tangentOk Then Exit Do
9879         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9880         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9882         doc.EditUndo2 1
9883         tangentAlign = 1 - tangentAlign
9884         tangentTry = tangentTry + 1
    Loop
9886     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9887     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9888     Remember "2", feature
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
9900     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9903     doc.ClearSelection2 True
9904     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9905     Set feature = InsertComponent("P01a", "P01a", transform, True)
9906     Remember "0", feature
9907     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9910     doc.ClearSelection2 True
9911     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9912     Set feature = InsertComponent("P16a", "P16a", transform, False)
9913     Remember "1", feature
9914     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9917     doc.ClearSelection2 True
9918     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9919     tangentTry = 0
9920     tangentAlign = 0
9921     tangentLog = ""
9922     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9924         doc.ClearSelection2 True
9925         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9926         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9927         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9928         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9929         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9930         If tangentOk Then Exit Do
9931         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9932         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9934         doc.EditUndo2 1
9935         tangentAlign = 1 - tangentAlign
9936         tangentTry = tangentTry + 1
    Loop
9938     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9939     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9940     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9949     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9952     doc.ClearSelection2 True
9953     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9954     Set feature = InsertComponent("P01a", "block", transform, True)
9955     Remember "0", feature
9956     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9959     doc.ClearSelection2 True
9960     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9961     Set feature = InsertComponent("P02a", "ring", transform, False)
9962     Remember "1", feature
9963     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9966     doc.ClearSelection2 True
9967     Set axis1 = WorldAxis(1, 0, 0)
9968     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9970     doc.ClearSelection2 True
9971     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9973     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9975     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9977     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9979     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9981     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9983     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9984     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9993     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9996     doc.ClearSelection2 True
9997     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9998     Set feature = InsertComponent("P01a", "block", transform, True)
9999     Remember "0", feature
10000     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10003     doc.ClearSelection2 True
10004     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10005     Set feature = InsertComponent("P02a", "ring", transform, False)
10006     Remember "1", feature
10007     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
10008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10010     doc.ClearSelection2 True
10011     Set axis1 = WorldAxis(1, 0, 0)
10012     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
10014     doc.ClearSelection2 True
10015     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
10017     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
10019     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
10021     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10023     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10025     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
10027     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
10028     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
10034     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10037     doc.ClearSelection2 True
10038     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10039     Set feature = InsertComponent("P01a", "block", transform, True)
10040     Remember "0", feature
10041     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10042     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10044     doc.ClearSelection2 True
10045     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10046     Set feature = InsertComponent("P02a", "ring", transform, False)
10047     Remember "1", feature
10048     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10049     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10051     doc.ClearSelection2 True
10052     AddConfigurationState "second", Array("ring"), "master"
10053     Set feature = lastFeature
10054     Remember "2", feature
End Sub

Private Sub Build92()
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
10074     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
10075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10077     doc.ClearSelection2 True
10078     AddConfigurationState "second", Array("ring"), "second"
10079     Set feature = lastFeature
10080     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
10086     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10089     doc.ClearSelection2 True
10090     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10091     Set feature = InsertComponent("P01a", "block", transform, True)
10092     Remember "0", feature
10093     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10094     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10096     doc.ClearSelection2 True
10097     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10098     Set feature = InsertComponent("P02a", "ring", transform, False)
10099     Remember "1", feature
10100     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10103     doc.ClearSelection2 True
10104     AddDisplayStateState "View1", Array("ring"), "Default"
10105     Set feature = lastFeature
10106     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
10112     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10113     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10115     doc.ClearSelection2 True
10116     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10117     Set feature = InsertComponent("P01a", "block", transform, True)
10118     Remember "0", feature
10119     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10122     doc.ClearSelection2 True
10123     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10124     Set feature = InsertComponent("P02a", "ring", transform, False)
10125     Remember "1", feature
10126     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10129     doc.ClearSelection2 True
10130     AddDisplayStateState "View1", Array("ring"), "View1"
10131     Set feature = lastFeature
10132     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10139     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10142     doc.ClearSelection2 True
10143     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10144     Set feature = InsertComponent("P01a", "block", transform, True)
10145     Remember "0", feature
10146     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10149     doc.ClearSelection2 True
10150     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10151     Set feature = InsertComponent("P02a", "ring", transform, False)
10152     Remember "1", feature
10153     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10156     doc.ClearSelection2 True
10157     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10159     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10161     doc.GraphicsRedraw2
10162     Set feature = lastFeature
10163     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10170     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10173     doc.ClearSelection2 True
10174     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10175     Set feature = InsertComponent("P01a", "block", transform, True)
10176     Remember "0", feature
10177     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10180     doc.ClearSelection2 True
10181     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10182     Set feature = InsertComponent("P02a", "ring", transform, False)
10183     Remember "1", feature
10184     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10187     doc.ClearSelection2 True
10188     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10190     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10192     doc.GraphicsRedraw2
10193     Set feature = lastFeature
10194     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10201     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10204     doc.ClearSelection2 True
10205     StartSketch "XZ", Nothing, 0.0#
10206     p = LocalPoint(0.0#, 0.0#, 0.0#)
10207     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10208     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10210     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10211     EndEntity
10212     Require segment, "Sketch entity creation failed"
10213     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10215     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10217     doc.SketchManager.InsertSketch True
10218     Set feature = NewestFeature()
10219     Remember "axis_circle", feature
10220     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10223     doc.ClearSelection2 True
10224     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10225     Remember "curve", feature
10226     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10229     doc.ClearSelection2 True
10230     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10231     Remember "profile_plane", feature
10232     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10235     doc.ClearSelection2 True
10236     StartSketchOnFeature Ref("profile_plane")
10237     VerifyProfilePlane
10238     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10239     ProfileCentre p
10240     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10241     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10243     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10244     EndEntity
10245     Require segment, "Sketch entity creation failed"
10246     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10247     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10249     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10251     doc.SketchManager.InsertSketch True
10252     Set feature = NewestFeature()
10253     Remember "profile", feature
10254     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10257     doc.ClearSelection2 True
10258     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10260     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10261     Set feature = Ref("curve")
10262     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10264     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10265     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10272     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10275     doc.ClearSelection2 True
10276     StartSketch "XZ", Nothing, 0.0#
10277     p = LocalPoint(0.0#, 0.0#, 0.0#)
10278     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10279     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10281     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10282     EndEntity
10283     Require segment, "Sketch entity creation failed"
10284     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10286     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10288     doc.SketchManager.InsertSketch True
10289     Set feature = NewestFeature()
10290     Remember "axis_circle", feature
10291     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10292     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10294     doc.ClearSelection2 True
10295     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10296     Remember "curve", feature
10297     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10300     doc.ClearSelection2 True
10301     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10302     Remember "profile_plane", feature
10303     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10306     doc.ClearSelection2 True
10307     StartSketchOnFeature Ref("profile_plane")
10308     VerifyProfilePlane
10309     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10310     ProfileCentre p
10311     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10312     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10314     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10315     EndEntity
10316     Require segment, "Sketch entity creation failed"
10317     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10318     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10320     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10322     doc.SketchManager.InsertSketch True
10323     Set feature = NewestFeature()
10324     Remember "profile", feature
10325     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10328     doc.ClearSelection2 True
10329     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10331     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10332     Set feature = Ref("curve")
10333     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10335     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10336     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10343     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10344     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10346     doc.ClearSelection2 True
10347     StartSketch "XZ", Nothing, 0.0#
10348     p = LocalPoint(0.0#, 0.0#, 0.0#)
10349     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10350     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10352     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10353     EndEntity
10354     Require segment, "Sketch entity creation failed"
10355     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10357     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10359     doc.SketchManager.InsertSketch True
10360     Set feature = NewestFeature()
10361     Remember "axis_circle", feature
10362     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10363     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10365     doc.ClearSelection2 True
10366     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10367     Remember "curve", feature
10368     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10369     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10371     doc.ClearSelection2 True
10372     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10373     Remember "profile_plane", feature
10374     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10375     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10377     doc.ClearSelection2 True
10378     StartSketchOnFeature Ref("profile_plane")
10379     VerifyProfilePlane
10380     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10381     ProfileCentre p
10382     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10383     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10385     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10386     EndEntity
10387     Require segment, "Sketch entity creation failed"
10388     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10389     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10391     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10393     doc.SketchManager.InsertSketch True
10394     Set feature = NewestFeature()
10395     Remember "profile", feature
10396     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10399     doc.ClearSelection2 True
10400     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10402     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10403     Set feature = Ref("curve")
10404     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10406     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10407     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10414     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10415     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10417     doc.ClearSelection2 True
10418     StartSketch "XZ", Nothing, 0.0#
10419     p = LocalPoint(0.0#, 0.0#, 0.0#)
10420     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10421     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10423     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10424     EndEntity
10425     Require segment, "Sketch entity creation failed"
10426     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10428     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10430     doc.SketchManager.InsertSketch True
10431     Set feature = NewestFeature()
10432     Remember "axis_circle", feature
10433     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10436     doc.ClearSelection2 True
10437     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10438     Remember "curve", feature
10439     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10440     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10442     doc.ClearSelection2 True
10443     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10444     Remember "profile_plane", feature
10445     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10448     doc.ClearSelection2 True
10449     StartSketchOnFeature Ref("profile_plane")
10450     VerifyProfilePlane
10451     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10452     ProfileCentre p
10453     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10454     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10456     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10457     EndEntity
10458     Require segment, "Sketch entity creation failed"
10459     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10460     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10462     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10464     doc.SketchManager.InsertSketch True
10465     Set feature = NewestFeature()
10466     Remember "profile", feature
10467     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10468     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10470     doc.ClearSelection2 True
10471     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10473     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10474     Set feature = Ref("curve")
10475     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10477     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10478     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10485     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10488     doc.ClearSelection2 True
10489     StartSketch "XZ", Nothing, 0.0#
10490     p = LocalPoint(0.0#, 0.0#, 0.0#)
10491     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10492     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10494     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10495     EndEntity
10496     Require segment, "Sketch entity creation failed"
10497     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10499     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10501     doc.SketchManager.InsertSketch True
10502     Set feature = NewestFeature()
10503     Remember "axis_circle", feature
10504     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10505     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10507     doc.ClearSelection2 True
10508     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10509     Remember "curve", feature
10510     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10513     doc.ClearSelection2 True
10514     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10515     Remember "profile_plane", feature
10516     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10519     doc.ClearSelection2 True
10520     StartSketchOnFeature Ref("profile_plane")
10521     VerifyProfilePlane
10522     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10523     ProfileCentre p
10524     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10525     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10527     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10528     EndEntity
10529     Require segment, "Sketch entity creation failed"
10530     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10531     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10533     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10535     doc.SketchManager.InsertSketch True
10536     Set feature = NewestFeature()
10537     Remember "profile", feature
10538     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10539     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10541     doc.ClearSelection2 True
10542     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10544     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10545     Set feature = Ref("curve")
10546     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10548     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10549     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10556     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10559     doc.ClearSelection2 True
10560     StartSketch "XZ", Nothing, 0.0#
10561     p = LocalPoint(0.0#, 0.0#, 0.0#)
10562     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10563     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10565     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10566     EndEntity
10567     Require segment, "Sketch entity creation failed"
10568     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10570     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10572     doc.SketchManager.InsertSketch True
10573     Set feature = NewestFeature()
10574     Remember "axis_circle", feature
10575     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10576     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10578     doc.ClearSelection2 True
10579     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10580     Remember "curve", feature
10581     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10584     doc.ClearSelection2 True
10585     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10586     Remember "profile_plane", feature
10587     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10590     doc.ClearSelection2 True
10591     StartSketchOnFeature Ref("profile_plane")
10592     VerifyProfilePlane
10593     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10594     ProfileCentre p
10595     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10596     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10598     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10599     EndEntity
10600     Require segment, "Sketch entity creation failed"
10601     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10602     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10604     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10606     doc.SketchManager.InsertSketch True
10607     Set feature = NewestFeature()
10608     Remember "profile", feature
10609     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10612     doc.ClearSelection2 True
10613     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10615     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10616     Set feature = Ref("curve")
10617     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10619     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10620     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10627     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10630     doc.ClearSelection2 True
10631     StartSketch "XZ", Nothing, 0.0#
10632     p = LocalPoint(0.0#, 0.0#, 0.0#)
10633     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10634     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10636     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10637     EndEntity
10638     Require segment, "Sketch entity creation failed"
10639     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10641     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10643     doc.SketchManager.InsertSketch True
10644     Set feature = NewestFeature()
10645     Remember "axis_circle", feature
10646     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10649     doc.ClearSelection2 True
10650     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10651     Remember "curve", feature
10652     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10653     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10655     doc.ClearSelection2 True
10656     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10657     Remember "profile_plane", feature
10658     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10661     doc.ClearSelection2 True
10662     StartSketchOnFeature Ref("profile_plane")
10663     VerifyProfilePlane
10664     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10665     ProfileCentre p
10666     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10667     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10669     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10670     EndEntity
10671     Require segment, "Sketch entity creation failed"
10672     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10673     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10675     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10677     doc.SketchManager.InsertSketch True
10678     Set feature = NewestFeature()
10679     Remember "profile", feature
10680     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10683     doc.ClearSelection2 True
10684     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10686     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10687     Set feature = Ref("curve")
10688     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10690     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10691     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10698     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10701     doc.ClearSelection2 True
10702     StartSketch "XZ", Nothing, 0.0#
10703     p = LocalPoint(0.0#, 0.0#, 0.0#)
10704     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10705     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10707     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10708     EndEntity
10709     Require segment, "Sketch entity creation failed"
10710     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10712     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10714     doc.SketchManager.InsertSketch True
10715     Set feature = NewestFeature()
10716     Remember "axis_circle", feature
10717     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10720     doc.ClearSelection2 True
10721     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10722     Remember "curve", feature
10723     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10726     doc.ClearSelection2 True
10727     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10728     Remember "profile_plane", feature
10729     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10732     doc.ClearSelection2 True
10733     StartSketchOnFeature Ref("profile_plane")
10734     VerifyProfilePlane
10735     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10736     ProfileCentre p
10737     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10738     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10740     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10741     EndEntity
10742     Require segment, "Sketch entity creation failed"
10743     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10744     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10746     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10748     doc.SketchManager.InsertSketch True
10749     Set feature = NewestFeature()
10750     Remember "profile", feature
10751     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10754     doc.ClearSelection2 True
10755     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10757     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10758     Set feature = Ref("curve")
10759     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10761     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10762     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10771     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10774     doc.ClearSelection2 True
10775     StartSketch "XZ", Nothing, 0.0#
10776     p = LocalPoint(0.0#, 0.0#, 0.0#)
10777     q = LocalPoint(0.04#, 0.0#, 0.0#)
10778     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10779     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10781     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10782     EndEntity
10783     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10785     segment.ConstructionGeometry = False
10786     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10787     p = LocalPoint(0.04#, 0.0#, 0.0#)
10788     q = LocalPoint(0.04#, 0.0#, 0.005#)
10789     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10790     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10792     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10793     EndEntity
10794     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10796     segment.ConstructionGeometry = False
10797     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10798     p = LocalPoint(0.04#, 0.0#, 0.005#)
10799     q = LocalPoint(0.005#, 0.0#, 0.005#)
10800     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10801     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10803     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10804     EndEntity
10805     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10807     segment.ConstructionGeometry = False
10808     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10809     p = LocalPoint(0.005#, 0.0#, 0.005#)
10810     q = LocalPoint(0.005#, 0.0#, 0.03#)
10811     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10812     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10814     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10815     EndEntity
10816     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10818     segment.ConstructionGeometry = False
10819     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10820     p = LocalPoint(0.005#, 0.0#, 0.03#)
10821     q = LocalPoint(0.0#, 0.0#, 0.03#)
10822     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10823     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10825     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10826     EndEntity
10827     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10829     segment.ConstructionGeometry = False
10830     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10831     p = LocalPoint(0.0#, 0.0#, 0.03#)
10832     q = LocalPoint(0.0#, 0.0#, 0.0#)
10833     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10834     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10836     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10837     EndEntity
10838     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10840     segment.ConstructionGeometry = False
10841     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10843     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10845     doc.SketchManager.InsertSketch True
10846     Set feature = NewestFeature()
10847     Remember "0", feature
10848     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10851     doc.ClearSelection2 True
10852     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10854     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10856     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10857     Remember "1", feature
10858     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10861     doc.ClearSelection2 True
10862     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10863     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10865     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10866     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10871     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10872     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10874     doc.ClearSelection2 True
10875     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10876     Set feature = doc
10877     Remember "0", feature
End Sub
