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
875                 entry = ProbeEntry(itemName, False, failure, "")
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

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 11 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin). Every route of the rounds 3-8 died at
    ' ISimpleFilletFeatureData2.AccessSelections on SolidWorks 2026; these avoid it, or call it on the feature's own data.
    Dim filletData As Object, feature As Object, edgeArray(0) As Object, edgeList As Variant
    Dim options As Long, count As Long, chosen As String
    Dim startRadius As Double, endRadius As Double
3509     chosen = probeCandidate
3510     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3511     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius))
3512     Set edgeArray(0) = edge
3513     edgeList = edgeArray
3514     If chosen = "fillet3-no-uniform-flag" Or chosen = "featurefillet-newer-api" Then
        ' Options Propagate|AttachEdges|KeepFeatures (193): UniformRadius (2, in the doc example route) is for constant radii.
3516         options = 1 Or 64 Or 128 Or straight
3517         Pick edge, False, 1
3518         callInputs = callInputs & " options=" & CStr(options) & " R1(m)=" & NumberList(Array(startRadius))
3519         If chosen = "fillet3-no-uniform-flag" Then
    stepLabel = currentIdentity & ": FeatureFillet3"
3521             Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
        Else
    stepLabel = currentIdentity & ": FeatureFillet"
3524             Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, radii, Empty, Empty)
        End If
3526         probeNote = chosen & ": options " & CStr(options) & ", Ftyp VariableRadius, " & IIf(feature Is Nothing, "no feature", "a feature")
3527         Set VariableFilletCandidate = feature
3528         Exit Function
    End If
3530     If chosen = "featuredata-no-access" Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3532         Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3533         If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3535         If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
    stepLabel = currentIdentity & ": IsMultipleRadius"
3537         filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": DefaultRadius"
3539         filletData.DefaultRadius = startRadius
    stepLabel = currentIdentity & ": Edges"
3541         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3543         count = filletData.FilletItemsCount
3544         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " after Edges, no AccessSelections"
3545         If count <> 2 Then Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge without AccessSelections; two end-vertex items expected (" & callInputs & ")"
3546         AssignFilletRadii filletData, edge, startRadius, endRadius
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3548         Set feature = doc.FeatureManager.CreateFeature(filletData)
3549         probeNote = "featuredata-no-access: " & callInputs
3550         Set VariableFilletCandidate = feature
3551         Exit Function
    End If
3553     Err.Raise 5, , "Unknown variable fillet candidate " & chosen
End Function

Private Sub AssignFilletRadii(ByVal filletData As Object, ByVal edge As Object, ByVal startRadius As Double, ByVal endRadius As Double)
    ' SetRadius on the two end-vertex fillet items; the item to vertex mapping is checked, never assumed.
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadii(1) As Double, matched As Long, k As Long, index As Long
    Dim assigned(1) As Boolean, failure As String
    stepLabel = currentIdentity & ": GetStartVertex"
3561     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3563     Set ends(1) = edge.GetEndVertex()
3564     endRadii(0) = startRadius: endRadii(1) = endRadius
    stepLabel = currentIdentity & ": FilletItemsCount"
3566     For index = 0 To filletData.FilletItemsCount - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3568         Set filletItem = filletData.GetFilletItemAtIndex(index)
3569         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3570         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3572         point = filletItem.GetPoint()
3573         failure = Err.Description
3574         If Err.Number <> 0 Then point = Empty
3575         Err.Clear
3576         On Error GoTo 0
3577         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3578         matched = -1
3579         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3581             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3583         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3584         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3585         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3587         filletData.SetRadius filletItem, endRadii(matched)
    Next index
3589     callInputs = callInputs & "; radii set start,end=" & NumberList(Array(startRadius, endRadius))
End Sub

Private Function YesNo(ByVal value As Boolean) As String
3593     If value Then
3594         YesNo = "True"
    Else
3596         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3605     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3607     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3609     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3610     If selected Or after = before + 1 Then
3611         If Not selected Then
3612             RecordMitigation "feature-select2-false-but-selected", True, True
3613             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3615         Exit Sub
    End If
3617     If Len(byNameType) > 0 Then
3618         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3620         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3622         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3623             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3624             Exit Sub
        End If
    End If
3627     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3633     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3634     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3636         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3638         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3640         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3641         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3642         If grew = 1 Then
3643             If i > 0 Then
3644                 RecordMitigation "start-point-select-type", True, True
3645                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3647             SelectStartPoint = CStr(kinds(i))
3648             Exit Function
        End If
    Next i
3651     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3657     If candidate Is Nothing Then
3658         Set made = NewestFeature()
    Else
3660         Set made = candidate
    End If
3662     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3664     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3666     shown = made.Name
3667     For Each piece In Split(LCase$(wanted), "|")
3668         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3670     If shown = beforeName Or Not found Then
3671         stepLabel = currentIdentity & ": " & apiName
3672         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3674     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3679     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3681     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3685     If returned Then Exit Sub
3686     RecordMitigation "variable-helix-call-returned-false", False, True
3687     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3695     Set helixData = helix.GetDefinition()
3696     If helixData Is Nothing Then
3697         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3698         Exit Sub
    End If
3700     pitchCount = "n/a"
3701     If wantVariable Then
3702         pitchCount = "unreadable"
3703         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3705         pitchCount = CStr(helixData.PitchCount)
3706         If Err.Number <> 0 Then pitchCount = "unreadable"
3707         Err.Clear
3708         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3711     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3713     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3718     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3719     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3721         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3723     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3725         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3727     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3729         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3731     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3732     If wantVariable And IsNumeric(pitchCount) Then
3733         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3735     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3742     doc.ClearSelection2 True
3743     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3744     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3746     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3747     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3748     HelixReadBack made, expected, label, False, 0
3749     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 10 candidates: HeightAndPitch with each region's
    ' cumulative height (the mean pitch of a region times its revolutions), or PitchAndRevolution with its revolutions; the sketch
    ' selected by Select2 or by name.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long, byHeight As Boolean
    Dim total As Double, argument As Double
3758     chosen = probeCandidate
3759     If Not IsVariableCandidate(chosen) Then chosen = "height-pitch-cumulative-height"
3760     byHeight = (Left$(chosen, 12) = "height-pitch")
3761     If byHeight Then defined = swHelixDefinedBy_HeightAndPitch Else defined = swHelixDefinedBy_PitchAndRevolution
    stepLabel = currentIdentity & ": ClearSelection2"
3763     doc.ClearSelection2 True
3764     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3765     beforeName = NewestName()
3766     If IsVariableCandidate(probeCandidate) Then probeNote = chosen & ": Helixdef " & CStr(defined) & ", region argument " & IIf(byHeight, "cumulative height", "revolutions")
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3768     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3770     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3771     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3772         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3773         If byHeight Then argument = total Else argument = regions(3 * i)
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3775         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(argument, regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3778     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3779     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3780     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
3781     Set BuildVariableHelix = made
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3786     IsVariableCandidate = (itemName = "height-pitch-cumulative-height" Or itemName = "revolution-pitch-revolutions")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3795     Set reference = curveFeature.GetSpecificFeature2()
3796     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3798     Set firstEdge = reference.GetFirstSegment()
3799     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3801     Set curveObject = firstEdge.GetCurve()
3802     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3804     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3806     values = curveObject.Evaluate2(startParameter, 1)
3807     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3808     first = LBound(values)
3809     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3810     For i = 0 To 2
3811         helixStart(i) = CDbl(values(first + i))
3812         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3814     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3815     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3816     For i = 0 To 2
3817         helixTangent(i) = helixTangent(i) / length
    Next i
3819     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3826     Set reference = curveFeature.GetSpecificFeature2()
3827     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3829     Set edge = reference.GetFirstSegment()
3830     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
3831     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
3833         count = reference.GetSegmentCount()
3834         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
3836             Set edge = reference.GetNextSegment()
3837             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
3840     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
3847     helixEndKnown = False
3848     On Error GoTo Unavailable
3849     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
3851     Set curveObject = lastEdge.GetCurve()
3852     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3854     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3856     values = curveObject.Evaluate2(endParameter, 1)
3857     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
3858     first = LBound(values)
3859     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
3860     For i = 0 To 2
3861         helixEnd(i) = CDbl(values(first + i))
3862         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
3864     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
3865     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
3866     For i = 0 To 2
3867         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
3869     helixEndKnown = True
3870     Exit Sub
Unavailable:
3872     helixEndKnown = False
3873     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
3880     Set edge = CurveEdge(curveFeature, wantEnd)
3881     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
3883         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
3886         Set vertex = edge.GetStartVertex()
    End If
3888     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3890     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3892     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3894     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3896     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3898     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
3899     If wantEnd Then
3900         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
3902         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
3910     If IsPlaneCandidate(probeCandidate) And InStr(probeCandidate, "+") > 0 Then mode = Mid$(probeCandidate, InStr(probeCandidate, "+") + 1)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3912     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
3913     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3915         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3917         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
3918         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3921         Set reference = curveFeature.GetSpecificFeature2()
3922         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
3924         count = reference.GetSegmentCount()
3925         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
3927         Set edge = reference.GetFirstSegment()
3928         For i = 1 To count
3929             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3931             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3933             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3935             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
3937             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3940         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
3941         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
3943         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
3948     IsPlaneCandidate = (itemName = "edge-start-vertex" Or itemName = "edge-start-vertex+path-segments" Or itemName = "edge-start-vertex+path-by-name" Or itemName = "curve-start-vertex" Or itemName = "edge-end-vertex" Or itemName = "origin-on-curve")
End Function

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3955     doc.SketchManager.Insert3DSketch True
3956     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
3957     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
3959     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
3960     EndEntity
3961     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3963     doc.SketchManager.Insert3DSketch True
3964     Set sketchFeature = NewestFeature()
3965     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3967     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3969     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3971     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
3973     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
3981     CurveStart curveFeature
3982     note = ""
3983     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
3984     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
3986     CurveEnd curveFeature
3987     chosen = probeCandidate
3988     If InStr(chosen, "+") > 0 Then chosen = Left$(chosen, InStr(chosen, "+") - 1)
3989     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
3991     doc.ClearSelection2 True
3992     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3993     first = swRefPlaneReferenceConstraint_Perpendicular
3994     second = swRefPlaneReferenceConstraint_Coincident
3995     If chosen = "origin-on-curve" Then
3996         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
3997         second = 0
3998         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4000         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4002         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4004         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4006     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4007     If IsPlaneCandidate(probeCandidate) Then probeNote = probeCandidate & ": " & how
4008     summary = SelectionSummary()
4009     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4011     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4012     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4013     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4018     If helixStartKnown Then
4019         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4021         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long
4029     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4031     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4032     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4033     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4034     first = LBound(matrix)
4035     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4036     If dotValue > 1# Then dotValue = 1#
4037     If dotValue < 0.000000000001 Then
4038         angle = 1.5707963267949
    Else
4040         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4042     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4044     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4047         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4048         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4049         If dotValue > 1# Then dotValue = 1#
4050         If dotValue < 0.000000000001 Then
4051             farAngle = 1.5707963267949
        Else
4053             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4055         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4057         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4058             RecordMitigation "profile-plane-through-curve-end", True, True
4059             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4060             For i = 0 To 2
4061                 helixStart(i) = helixEnd(i)
4062                 helixTangent(i) = helixEndTangent(i)
            Next i
4064             localValues = farValues
4065             angle = farAngle
4066             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4069     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4070     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4076     doc.ClearSelection2 True
4077     sketchPlane = "on_plane"
4078     Require planeFeature, "Profile plane was not built"
4079     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4081     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4083     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4088     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4089     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4090     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4097     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4099     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4101     Set centrePoint = circleSegment.GetCenterPoint2()
4102     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4104     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4106     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4108     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4110     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4112     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4113     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4115     doc.SketchAddConstraints "sgATPIERCE"
4116     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4117     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4119     doc.ClearSelection2 True
4120     Exit Sub
Skipped:
4122     reason = Err.Description
4123     On Error Resume Next
4124     RecordMitigation "pierce-relation-skipped", True, True
4125     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4126     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4128     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4132     Select Case index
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
4244     Select Case index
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
4356     Select Case index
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
4368     Select Case index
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
4480     checkFailures = ""
4481     checkReport = ""
4482     Select Case index
        Case 0
4484             ExpectVolume 6000.0#
4485             ExpectBound 0, -1, -10.0#
4486             ExpectBound 1, -1, -15.0#
4487             ExpectBound 2, -1, 0.0#
4488             ExpectBound 0, 1, 10.0#
4489             ExpectBound 1, 1, 15.0#
4490             ExpectBound 2, 1, 10.0#
        Case 1
4492             ExpectVolume 7200.0#
4493             ExpectBound 0, -1, -10.0#
4494             ExpectBound 1, -1, -15.0#
4495             ExpectBound 2, -1, 0.0#
4496             ExpectBound 0, 1, 10.0#
4497             ExpectBound 1, 1, 15.0#
4498             ExpectBound 2, 1, 12.0#
        Case 2
4500             ExpectVolume 62831.85#
4501             ExpectBound 0, -1, -30.0#
4502             ExpectBound 1, -1, -30.0#
4503             ExpectBound 2, -1, 0.0#
4504             ExpectBound 0, 1, 30.0#
4505             ExpectBound 1, 1, 30.0#
4506             ExpectBound 2, 1, 40.0#
        Case 3
4508             ExpectVolume 47123.89#
4509             ExpectBound 2, -1, 0.0#
4510             ExpectBound 2, 1, 40.0#
        Case 4
4512             ExpectVolume 5803.65#
4513             ExpectBound 0, -1, -10.0#
4514             ExpectBound 1, -1, -15.0#
4515             ExpectBound 2, -1, 0.0#
4516             ExpectBound 0, 1, 10.0#
4517             ExpectBound 1, 1, 15.0#
4518             ExpectBound 2, 1, 10.0#
        Case 5
4520             ExpectVolume 5671.7#
4521             ExpectBound 0, -1, -10.0#
4522             ExpectBound 1, -1, -15.0#
4523             ExpectBound 2, -1, 0.0#
4524             ExpectBound 0, 1, 10.0#
4525             ExpectBound 1, 1, 15.0#
4526             ExpectBound 2, 1, 10.0#
        Case 6
4528             ExpectVolume 5991.42#
4529             ExpectBound 0, -1, -10.0#
4530             ExpectBound 1, -1, -15.0#
4531             ExpectBound 2, -1, 0.0#
4532             ExpectBound 0, 1, 10.0#
4533             ExpectBound 1, 1, 15.0#
4534             ExpectBound 2, 1, 10.0#
        Case 7
4536             ExpectVolume 5980.69#
4537             ExpectBound 0, -1, -10.0#
4538             ExpectBound 1, -1, -15.0#
4539             ExpectBound 2, -1, 0.0#
4540             ExpectBound 0, 1, 10.0#
4541             ExpectBound 1, 1, 15.0#
4542             ExpectBound 2, 1, 10.0#
        Case 8
4544             ExpectVolume 5982.83#
4545             ExpectBound 0, -1, -10.0#
4546             ExpectBound 1, -1, -15.0#
4547             ExpectBound 2, -1, 0.0#
4548             ExpectBound 0, 1, 10.0#
4549             ExpectBound 1, 1, 15.0#
4550             ExpectBound 2, 1, 10.0#
        Case 9
4552             ExpectBound 0, -1, -10.0#
4553             ExpectBound 1, -1, -15.0#
4554             ExpectBound 2, -1, 0.0#
4555             ExpectBound 0, 1, 10.0#
4556             ExpectBound 1, 1, 15.0#
4557             ExpectBound 2, 1, 10.0#
        Case 10
4559             ExpectBound 0, -1, -10.0#
4560             ExpectBound 1, -1, -15.0#
4561             ExpectBound 2, -1, 0.0#
4562             ExpectBound 0, 1, 10.0#
4563             ExpectBound 1, 1, 15.0#
4564             ExpectBound 2, 1, 10.0#
        Case 11
4566             ExpectVolume 5990.0#
4567             ExpectBound 0, -1, -10.0#
4568             ExpectBound 1, -1, -15.0#
4569             ExpectBound 2, -1, 0.0#
4570             ExpectBound 0, 1, 10.0#
4571             ExpectBound 1, 1, 15.0#
4572             ExpectBound 2, 1, 10.0#
        Case 12
4574             ExpectVolume 5977.5#
4575             ExpectBound 0, -1, -10.0#
4576             ExpectBound 1, -1, -15.0#
4577             ExpectBound 2, -1, 0.0#
4578             ExpectBound 0, 1, 10.0#
4579             ExpectBound 1, 1, 15.0#
4580             ExpectBound 2, 1, 10.0#
        Case 13
4582             ExpectVolume 5980.0#
4583             ExpectBound 0, -1, -10.0#
4584             ExpectBound 1, -1, -15.0#
4585             ExpectBound 2, -1, 0.0#
4586             ExpectBound 0, 1, 10.0#
4587             ExpectBound 1, 1, 15.0#
4588             ExpectBound 2, 1, 10.0#
        Case 14
4590             ExpectVolume 5980.0#
4591             ExpectBound 0, -1, -10.0#
4592             ExpectBound 1, -1, -15.0#
4593             ExpectBound 2, -1, 0.0#
4594             ExpectBound 0, 1, 10.0#
4595             ExpectBound 1, 1, 15.0#
4596             ExpectBound 2, 1, 10.0#
        Case 15
4598             ExpectVolume 5976.91#
4599             ExpectBound 0, -1, -10.0#
4600             ExpectBound 1, -1, -15.0#
4601             ExpectBound 2, -1, 0.0#
4602             ExpectBound 0, 1, 10.0#
4603             ExpectBound 1, 1, 15.0#
4604             ExpectBound 2, 1, 10.0#
        Case 16
4606             ExpectVolume 5976.91#
4607             ExpectBound 0, -1, -10.0#
4608             ExpectBound 1, -1, -15.0#
4609             ExpectBound 2, -1, 0.0#
4610             ExpectBound 0, 1, 10.0#
4611             ExpectBound 1, 1, 15.0#
4612             ExpectBound 2, 1, 10.0#
        Case 17
4614             ExpectVolume 2098.5#
4615             ExpectBound 0, -1, -10.0#
4616             ExpectBound 1, -1, -15.0#
4617             ExpectBound 2, -1, 0.0#
4618             ExpectBound 0, 1, 10.0#
4619             ExpectBound 1, 1, 15.0#
4620             ExpectBound 2, 1, 10.0#
        Case 18
4622             ExpectVolume 2672.0#
4623             ExpectBound 0, -1, -10.0#
4624             ExpectBound 1, -1, -15.0#
4625             ExpectBound 2, -1, 0.0#
4626             ExpectBound 0, 1, 10.0#
4627             ExpectBound 1, 1, 15.0#
4628             ExpectBound 2, 1, 10.0#
        Case 19
4630             ExpectVolume 11623.01#
4631             ExpectBound 0, -1, 0.0#
4632             ExpectBound 1, -1, 0.0#
4633             ExpectBound 2, -1, 0.0#
4634             ExpectBound 0, 1, 60.0#
4635             ExpectBound 1, 1, 40.0#
4636             ExpectBound 2, 1, 5.0#
        Case 20
4638             ExpectVolume 11497.35#
4639             ExpectBound 0, -1, 0.0#
4640             ExpectBound 1, -1, 0.0#
4641             ExpectBound 2, -1, 0.0#
4642             ExpectBound 0, 1, 60.0#
4643             ExpectBound 1, 1, 40.0#
4644             ExpectBound 2, 1, 5.0#
        Case 21
4646             ExpectVolume 13288.94#
4647             ExpectBound 0, -1, -30.0#
4648             ExpectBound 1, -1, -30.0#
4649             ExpectBound 2, -1, 0.0#
4650             ExpectBound 0, 1, 30.0#
4651             ExpectBound 1, 1, 30.0#
4652             ExpectBound 2, 1, 5.0#
        Case 22
4654             ExpectVolume 13006.19#
4655             ExpectBound 0, -1, -30.0#
4656             ExpectBound 1, -1, -30.0#
4657             ExpectBound 2, -1, 0.0#
4658             ExpectBound 0, 1, 30.0#
4659             ExpectBound 1, 1, 30.0#
4660             ExpectBound 2, 1, 5.0#
        Case 23
4662             ExpectVolume 6250.0#
4663             ExpectBound 0, -1, -10.0#
4664             ExpectBound 1, -1, -20.0#
4665             ExpectBound 2, -1, 0.0#
4666             ExpectBound 0, 1, 10.0#
4667             ExpectBound 1, 1, 20.0#
4668             ExpectBound 2, 1, 10.0#
        Case 24
4670             ExpectVolume 6300.0#
4671             ExpectBound 0, -1, -10.0#
4672             ExpectBound 1, -1, -20.0#
4673             ExpectBound 2, -1, 0.0#
4674             ExpectBound 0, 1, 10.0#
4675             ExpectBound 1, 1, 20.0#
4676             ExpectBound 2, 1, 10.0#
        Case 25
4678             ExpectVolume 825.71#
        Case 26
4680             ExpectVolume 1290.17#
        Case 27
4682             ExpectBound 0, -1, -10.0#
4683             ExpectBound 1, -1, -10.0#
4684             ExpectBound 2, -1, 0.0#
4685             ExpectBound 0, 1, 10.0#
4686             ExpectBound 1, 1, 10.0#
4687             ExpectBound 2, 1, 30.0#
        Case 28
4689             ExpectBound 0, -1, -10.0#
4690             ExpectBound 1, -1, -10.0#
4691             ExpectBound 2, -1, 0.0#
4692             ExpectBound 0, 1, 10.0#
4693             ExpectBound 1, 1, 10.0#
4694             ExpectBound 2, 1, 40.0#
        Case 29
4696             ExpectVolume 6000.0#
4697             ExpectSize 0, 20.0#
4698             ExpectSize 1, 30.0#
4699             ExpectSize 2, 10.0#
        Case 30
4701             ExpectVolume 9375.0#
4702             ExpectSize 0, 25.0#
4703             ExpectSize 1, 30.0#
4704             ExpectSize 2, 12.5#
        Case 31
4706             ExpectVolume 392.7#
4707             ExpectBound 0, -1, -5.0#
4708             ExpectBound 1, -1, -5.0#
4709             ExpectBound 2, -1, 15.0#
4710             ExpectBound 0, 1, 5.0#
4711             ExpectBound 1, 1, 5.0#
4712             ExpectBound 2, 1, 20.0#
        Case 32
4714             ExpectVolume 392.7#
4715             ExpectBound 0, -1, -5.0#
4716             ExpectBound 1, -1, -5.0#
4717             ExpectBound 2, -1, 20.0#
4718             ExpectBound 0, 1, 5.0#
4719             ExpectBound 1, 1, 5.0#
4720             ExpectBound 2, 1, 25.0#
        Case 33
4722             ExpectVolume 299.43#
        Case 34
4724             ExpectVolume 318.09#
        Case 35
4726             ExpectVolume 6000.0#
4727             ExpectBound 0, -1, -10.0#
4728             ExpectBound 1, -1, -15.0#
4729             ExpectBound 2, -1, 0.0#
4730             ExpectBound 0, 1, 10.0#
4731             ExpectBound 1, 1, 15.0#
4732             ExpectBound 2, 1, 10.0#
        Case 36
4734             ExpectVolume 6000.0#
4735             ExpectBound 0, -1, -10.0#
4736             ExpectBound 1, -1, -15.0#
4737             ExpectBound 2, -1, 0.0#
4738             ExpectBound 0, 1, 10.0#
4739             ExpectBound 1, 1, 15.0#
4740             ExpectBound 2, 1, 10.0#
        Case 37
4742             ExpectVolume 392.7#
4743             ExpectSize 0, 5.0#
4744             ExpectSize 1, 5.0#
4745             ExpectSize 2, 20.0#
        Case 38
4747             ExpectVolume 12000.0#
4748             ExpectBound 0, -1, 0.0#
4749             ExpectBound 1, -1, 0.0#
4750             ExpectBound 2, -1, 0.0#
4751             ExpectBound 0, 1, 100.0#
4752             ExpectBound 1, 1, 60.0#
4753             ExpectBound 2, 1, 2.0#
4754             ExpectSheet "bend_radius", 1.0#
4755             ExpectSheet "k_factor", 0.44#
4756             ExpectSheet "thickness", 2.0#
        Case 39
4758             ExpectVolume 15000.0#
4759             ExpectBound 0, -1, 0.0#
4760             ExpectBound 1, -1, 0.0#
4761             ExpectBound 2, -1, 0.0#
4762             ExpectBound 0, 1, 100.0#
4763             ExpectBound 1, 1, 60.0#
4764             ExpectBound 2, 1, 2.5#
4765             ExpectSheet "bend_radius", 1.0#
4766             ExpectSheet "k_factor", 0.44#
4767             ExpectSheet "thickness", 2.5#
        Case 40
4769             ExpectVolume 15428.32#
4770             ExpectBound 0, -1, 0.0#
4771             ExpectBound 1, -1, 0.0#
4772             ExpectBound 2, -1, 0.0#
4773             ExpectBound 0, 1, 100.0#
4774             ExpectBound 2, 1, 20.0#
4775             ExpectSheet "bend_radius", 1.0#
4776             ExpectSheet "k_factor", 0.44#
4777             ExpectSheet "thickness", 2.0#
        Case 41
4779             ExpectVolume 16428.32#
4780             ExpectBound 0, -1, 0.0#
4781             ExpectBound 1, -1, 0.0#
4782             ExpectBound 2, -1, 0.0#
4783             ExpectBound 0, 1, 100.0#
4784             ExpectBound 2, 1, 25.0#
4785             ExpectSheet "bend_radius", 1.0#
4786             ExpectSheet "k_factor", 0.44#
4787             ExpectSheet "thickness", 2.0#
        Case 42
4789             ExpectSheet "bend_radius", 1.0#
4790             ExpectSheet "k_factor", 0.44#
4791             ExpectSheet "thickness", 2.0#
        Case 43
4793             ExpectSheet "bend_radius", 1.0#
4794             ExpectSheet "k_factor", 0.44#
4795             ExpectSheet "thickness", 2.0#
        Case 44
4797             ExpectSheet "bend_radius", 1.0#
4798             ExpectSheet "k_factor", 0.44#
4799             ExpectSheet "thickness", 2.0#
        Case 45
4801             ExpectBound 0, -1, 0.0#
4802             ExpectBound 1, -1, 0.0#
4803             ExpectBound 2, -1, 0.0#
4804             ExpectBound 0, 1, 100.0#
4805             ExpectBound 2, 1, 20.0#
4806             ExpectSheet "bend_radius", 1.0#
4807             ExpectSheet "k_factor", 0.44#
4808             ExpectSheet "thickness", 2.0#
        Case 46
4810             ExpectBound 0, -1, 0.0#
4811             ExpectBound 1, -1, 0.0#
4812             ExpectBound 2, -1, 0.0#
4813             ExpectBound 0, 1, 100.0#
4814             ExpectBound 2, 1, 20.0#
4815             ExpectSheet "bend_radius", 1.0#
4816             ExpectSheet "k_factor", 0.44#
4817             ExpectSheet "thickness", 2.0#
        Case 47
4819             ExpectVolume 15428.32#
4820             ExpectBound 0, -1, 0.0#
4821             ExpectBound 1, -1, 0.0#
4822             ExpectBound 2, -1, 0.0#
4823             ExpectBound 0, 1, 100.0#
4824             ExpectBound 2, 1, 20.0#
4825             ExpectSheet "bend_radius", 1.0#
4826             ExpectSheet "k_factor", 0.44#
4827             ExpectSheet "thickness", 2.0#
        Case 49
4829             ExpectBound 0, -1, 0.0#
4830             ExpectBound 1, -1, 0.0#
4831             ExpectBound 2, -1, 0.0#
4832             ExpectBound 2, 1, 20.0#
4833             ExpectSheet "bend_radius", 1.0#
4834             ExpectSheet "k_factor", 0.44#
4835             ExpectSheet "thickness", 2.0#
        Case 50
4837             ExpectBound 0, -1, 0.0#
4838             ExpectBound 1, -1, 0.0#
4839             ExpectBound 2, -1, 0.0#
4840             ExpectBound 2, 1, 20.0#
4841             ExpectSheet "bend_radius", 1.0#
4842             ExpectSheet "k_factor", 0.44#
4843             ExpectSheet "thickness", 2.0#
        Case 51
4845             ExpectBound 0, -1, 0.0#
4846             ExpectBound 1, -1, 0.0#
4847             ExpectBound 2, -1, 0.0#
4848             ExpectBound 2, 1, 20.0#
4849             ExpectSheet "bend_radius", 1.0#
4850             ExpectSheet "k_factor", 0.44#
4851             ExpectSheet "thickness", 2.0#
        Case 52
4853             ExpectBound 0, -1, 0.0#
4854             ExpectBound 1, -1, 0.0#
4855             ExpectBound 2, -1, 0.0#
4856             ExpectBound 2, 1, 20.0#
4857             ExpectSheet "bend_radius", 1.0#
4858             ExpectSheet "k_factor", 0.44#
4859             ExpectSheet "thickness", 2.0#
        Case 53
4861             ExpectBound 0, -1, 0.0#
4862             ExpectBound 1, -1, 0.0#
4863             ExpectBound 2, -1, 0.0#
4864             ExpectBound 2, 1, 20.0#
4865             ExpectSheet "bend_radius", 1.0#
4866             ExpectSheet "k_factor", 0.44#
4867             ExpectSheet "thickness", 2.0#
        Case 54
4869             ExpectBound 0, -1, 0.0#
4870             ExpectBound 1, -1, 0.0#
4871             ExpectBound 2, -1, 0.0#
4872             ExpectBound 2, 1, 20.0#
4873             ExpectSheet "bend_radius", 1.0#
4874             ExpectSheet "k_factor", 0.44#
4875             ExpectSheet "thickness", 2.0#
        Case 55
4877             ExpectVolume 16970.8#
4878             ExpectSheet "bend_radius", 1.0#
4879             ExpectSheet "k_factor", 0.44#
4880             ExpectSheet "thickness", 2.0#
        Case 56
4882             ExpectVolume 17027.88#
4883             ExpectSheet "bend_radius", 1.0#
4884             ExpectSheet "k_factor", 0.44#
4885             ExpectSheet "thickness", 2.0#
        Case 60
4887             ExpectVolume 16970.8#
4888             ExpectSheet "bend_radius", 1.0#
4889             ExpectSheet "k_factor", 0.44#
4890             ExpectSheet "thickness", 2.0#
        Case 61
4892             ExpectSheet "bend_radius", 1.0#
4893             ExpectSheet "k_factor", 0.44#
4894             ExpectSheet "thickness", 2.0#
        Case 62
4896             ExpectBound 0, -1, 0.0#
4897             ExpectBound 1, -1, 0.0#
4898             ExpectBound 2, -1, 0.0#
4899             ExpectBound 2, 1, 20.0#
4900             ExpectSheet "bend_radius", 1.0#
4901             ExpectSheet "k_factor", 0.44#
4902             ExpectSheet "thickness", 2.0#
        Case 63
4904             ExpectVolume 15428.32#
4905             ExpectSheet "bend_radius", 1.0#
4906             ExpectSheet "k_factor", 0.44#
4907             ExpectSheet "thickness", 2.0#
        Case 64
4909             ExpectVolume 15428.32#
4910             ExpectSheet "bend_radius", 1.0#
4911             ExpectSheet "k_factor", 0.44#
4912             ExpectSheet "thickness", 2.0#
        Case 65
4914             ExpectVolume 15428.32#
4915             ExpectSheet "bend_radius", 1.0#
4916             ExpectSheet "k_factor", 0.44#
4917             ExpectSheet "thickness", 2.0#
        Case 66
4919             ExpectVolume 15428.32#
4920             ExpectSheet "bend_radius", 1.0#
4921             ExpectSheet "k_factor", 0.44#
4922             ExpectSheet "thickness", 2.0#
        Case 67
4924             ExpectVolume 11996.14#
4925             ExpectBound 0, -1, 0.0#
4926             ExpectBound 1, -1, 0.0#
4927             ExpectBound 2, -1, 0.0#
4928             ExpectBound 0, 1, 100.0#
4929             ExpectBound 1, 1, 60.0#
4930             ExpectBound 2, 1, 2.0#
4931             ExpectSheet "bend_radius", 1.0#
4932             ExpectSheet "k_factor", 0.44#
4933             ExpectSheet "thickness", 2.0#
        Case 68
4935             ExpectVolume 11989.27#
4936             ExpectBound 0, -1, 0.0#
4937             ExpectBound 1, -1, 0.0#
4938             ExpectBound 2, -1, 0.0#
4939             ExpectBound 0, 1, 100.0#
4940             ExpectBound 1, 1, 60.0#
4941             ExpectBound 2, 1, 2.0#
4942             ExpectSheet "bend_radius", 1.0#
4943             ExpectSheet "k_factor", 0.44#
4944             ExpectSheet "thickness", 2.0#
        Case 69
4946             ExpectVolume 11984.55#
4947             ExpectBound 0, -1, 0.0#
4948             ExpectBound 1, -1, 0.0#
4949             ExpectBound 2, -1, 0.0#
4950             ExpectBound 0, 1, 100.0#
4951             ExpectBound 1, 1, 60.0#
4952             ExpectBound 2, 1, 2.0#
4953             ExpectSheet "bend_radius", 1.0#
4954             ExpectSheet "k_factor", 0.44#
4955             ExpectSheet "thickness", 2.0#
        Case 70
4957             ExpectVolume 11943.45#
4958             ExpectBound 0, -1, 0.0#
4959             ExpectBound 1, -1, 0.0#
4960             ExpectBound 2, -1, 0.0#
4961             ExpectBound 0, 1, 100.0#
4962             ExpectBound 1, 1, 60.0#
4963             ExpectBound 2, 1, 2.0#
4964             ExpectSheet "bend_radius", 1.0#
4965             ExpectSheet "k_factor", 0.44#
4966             ExpectSheet "thickness", 2.0#
        Case 71
4968             ExpectVolume 11830.35#
4969             ExpectBound 0, -1, 0.0#
4970             ExpectBound 1, -1, 0.0#
4971             ExpectBound 2, -1, 0.0#
4972             ExpectBound 0, 1, 100.0#
4973             ExpectBound 1, 1, 60.0#
4974             ExpectBound 2, 1, 2.0#
4975             ExpectSheet "bend_radius", 1.0#
4976             ExpectSheet "k_factor", 0.44#
4977             ExpectSheet "thickness", 2.0#
        Case 72
4979             ExpectVolume 11660.71#
4980             ExpectBound 0, -1, 0.0#
4981             ExpectBound 1, -1, 0.0#
4982             ExpectBound 2, -1, 0.0#
4983             ExpectBound 0, 1, 100.0#
4984             ExpectBound 1, 1, 60.0#
4985             ExpectBound 2, 1, 2.0#
4986             ExpectSheet "bend_radius", 1.0#
4987             ExpectSheet "k_factor", 0.44#
4988             ExpectSheet "thickness", 2.0#
        Case 73
4990             ExpectVolume 11660.71#
4991             ExpectBound 0, -1, 0.0#
4992             ExpectBound 1, -1, 0.0#
4993             ExpectBound 2, -1, 0.0#
4994             ExpectBound 0, 1, 100.0#
4995             ExpectBound 1, 1, 60.0#
4996             ExpectBound 2, 1, 2.0#
4997             ExpectSheet "bend_radius", 1.0#
4998             ExpectSheet "k_factor", 0.44#
4999             ExpectSheet "thickness", 2.0#
        Case 97
5001             ExpectVolume 792.06#
5002             ExpectBound 0, -1, -11.0#
5003             ExpectBound 1, -1, -0.997#
5004             ExpectBound 2, -1, -11.0#
5005             ExpectBound 0, 1, 11.0#
5006             ExpectBound 1, 1, 20.997#
5007             ExpectBound 2, 1, 11.0#
        Case 98
5009             ExpectVolume 792.06#
5010             ExpectBound 0, -1, -11.0#
5011             ExpectBound 1, -1, -20.997#
5012             ExpectBound 2, -1, -11.0#
5013             ExpectBound 0, 1, 11.0#
5014             ExpectBound 1, 1, 0.997#
5015             ExpectBound 2, 1, 11.0#
        Case 99
5017             ExpectVolume 792.06#
5018             ExpectBound 0, -1, -11.0#
5019             ExpectBound 1, -1, -0.997#
5020             ExpectBound 2, -1, -11.0#
5021             ExpectBound 0, 1, 11.0#
5022             ExpectBound 1, 1, 20.997#
5023             ExpectBound 2, 1, 11.0#
        Case 100
5025             ExpectVolume 792.06#
5026             ExpectBound 0, -1, -11.0#
5027             ExpectBound 1, -1, -0.997#
5028             ExpectBound 2, -1, -11.0#
5029             ExpectBound 0, 1, 11.0#
5030             ExpectBound 1, 1, 20.997#
5031             ExpectBound 2, 1, 11.0#
        Case 101
5033             ExpectVolume 792.06#
5034             ExpectBound 0, -1, -11.0#
5035             ExpectBound 1, -1, -0.997#
5036             ExpectBound 2, -1, -11.0#
5037             ExpectBound 0, 1, 11.0#
5038             ExpectBound 1, 1, 20.997#
5039             ExpectBound 2, 1, 11.0#
        Case 102
5041             ExpectVolume 1580.51#
5042             ExpectBound 1, -1, -1.0#
5043             ExpectBound 1, 1, 1.0#
5044             ExpectSize 0, 59.512#
5045             ExpectSize 1, 2.0#
5046             ExpectSize 2, 57.023#
        Case 103
5048             ExpectBound 1, -1, -0.997#
5049             ExpectBound 1, 1, 20.998#
5050             ExpectSize 0, 28.612#
5051             ExpectSize 1, 21.995#
5052             ExpectSize 2, 28.173#
        Case 104
5054             ExpectBound 0, -1, -11.0#
5055             ExpectBound 1, -1, -0.997#
5056             ExpectBound 2, -1, -11.0#
5057             ExpectBound 0, 1, 11.0#
5058             ExpectBound 2, 1, 11.0#
        Case 105
5060             ExpectVolume 9608.63#
5061             ExpectBound 0, -1, 0.0#
5062             ExpectBound 1, -1, 0.0#
5063             ExpectBound 2, -1, 0.0#
5064             ExpectBound 0, 1, 40.0#
5065             ExpectBound 1, 1, 30.0#
5066             ExpectBound 2, 1, 30.0#
    End Select
5068     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5072     Select Case index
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
        Case 104: CandidateCount = 2
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
5099     Select Case index
        Case 9
5101             If number = 1 Then CandidateName = "legacy-routes"
5102             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
5103             If number = 3 Then CandidateName = "featurefillet-newer-api"
5104             If number = 4 Then CandidateName = "featuredata-no-access"
        Case 10
5106             If number = 1 Then CandidateName = "legacy-routes"
5107             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
5108             If number = 3 Then CandidateName = "featurefillet-newer-api"
5109             If number = 4 Then CandidateName = "featuredata-no-access"
        Case 49
5111             If number = 1 Then CandidateName = "length-less-thickness"
5112             If number = 2 Then CandidateName = "profile-less-thickness"
5113             If number = 3 Then CandidateName = "offset-less-thickness"
5114             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5116             If number = 1 Then CandidateName = "length-less-thickness"
5117             If number = 2 Then CandidateName = "profile-less-thickness"
5118             If number = 3 Then CandidateName = "offset-less-thickness"
5119             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5121             If number = 1 Then CandidateName = "length-less-thickness"
5122             If number = 2 Then CandidateName = "profile-less-thickness"
5123             If number = 3 Then CandidateName = "offset-less-thickness"
5124             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5126             If number = 1 Then CandidateName = "length-less-thickness"
5127             If number = 2 Then CandidateName = "profile-less-thickness"
5128             If number = 3 Then CandidateName = "offset-less-thickness"
5129             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5131             If number = 1 Then CandidateName = "length-less-thickness"
5132             If number = 2 Then CandidateName = "profile-less-thickness"
5133             If number = 3 Then CandidateName = "offset-less-thickness"
5134             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5136             If number = 1 Then CandidateName = "length-less-thickness"
5137             If number = 2 Then CandidateName = "profile-less-thickness"
5138             If number = 3 Then CandidateName = "offset-less-thickness"
5139             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5141             If number = 1 Then CandidateName = "reverse-false"
5142             If number = 2 Then CandidateName = "reverse-true"
5143             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5144             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5146             If number = 1 Then CandidateName = "reverse-false"
5147             If number = 2 Then CandidateName = "reverse-true"
5148             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5149             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5151             If number = 1 Then CandidateName = "reverse-false"
5152             If number = 2 Then CandidateName = "reverse-true"
5153             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5154             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5156             If number = 1 Then CandidateName = "reverse-false"
5157             If number = 2 Then CandidateName = "reverse-true"
5158             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5159             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5161             If number = 1 Then CandidateName = "length-less-thickness"
5162             If number = 2 Then CandidateName = "profile-less-thickness"
5163             If number = 3 Then CandidateName = "offset-less-thickness"
5164             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5166             If number = 1 Then CandidateName = "edge-distance-align1"
5167             If number = 2 Then CandidateName = "edge-distance-align2"
5168             If number = 3 Then CandidateName = "face-distance-align1"
5169             If number = 4 Then CandidateName = "face-distance-align2"
5170             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5172             If number = 1 Then CandidateName = "edge-start-vertex"
5173             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5174             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5175             If number = 4 Then CandidateName = "curve-start-vertex"
5176             If number = 5 Then CandidateName = "edge-end-vertex"
5177             If number = 6 Then CandidateName = "origin-on-curve"
        Case 98
5179             If number = 1 Then CandidateName = "edge-start-vertex"
5180             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5181             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5182             If number = 4 Then CandidateName = "curve-start-vertex"
5183             If number = 5 Then CandidateName = "edge-end-vertex"
5184             If number = 6 Then CandidateName = "origin-on-curve"
        Case 99
5186             If number = 1 Then CandidateName = "edge-start-vertex"
5187             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5188             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5189             If number = 4 Then CandidateName = "curve-start-vertex"
5190             If number = 5 Then CandidateName = "edge-end-vertex"
5191             If number = 6 Then CandidateName = "origin-on-curve"
        Case 100
5193             If number = 1 Then CandidateName = "edge-start-vertex"
5194             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5195             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5196             If number = 4 Then CandidateName = "curve-start-vertex"
5197             If number = 5 Then CandidateName = "edge-end-vertex"
5198             If number = 6 Then CandidateName = "origin-on-curve"
        Case 101
5200             If number = 1 Then CandidateName = "edge-start-vertex"
5201             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5202             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5203             If number = 4 Then CandidateName = "curve-start-vertex"
5204             If number = 5 Then CandidateName = "edge-end-vertex"
5205             If number = 6 Then CandidateName = "origin-on-curve"
        Case 102
5207             If number = 1 Then CandidateName = "edge-start-vertex"
5208             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5209             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5210             If number = 4 Then CandidateName = "curve-start-vertex"
5211             If number = 5 Then CandidateName = "edge-end-vertex"
5212             If number = 6 Then CandidateName = "origin-on-curve"
        Case 103
5214             If number = 1 Then CandidateName = "edge-start-vertex"
5215             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5216             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5217             If number = 4 Then CandidateName = "curve-start-vertex"
5218             If number = 5 Then CandidateName = "edge-end-vertex"
5219             If number = 6 Then CandidateName = "origin-on-curve"
        Case 104
5221             If number = 1 Then CandidateName = "height-pitch-cumulative-height"
5222             If number = 2 Then CandidateName = "revolution-pitch-revolutions"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5227     Select Case index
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
5339     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5343     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5349     Select Case index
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
5425             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5426             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5428             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5429             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5431             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5432             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5434             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5435             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5437             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5438             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5440             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5441             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5443             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5444             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5446             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5447             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5449             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5450             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5452             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5453             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5455             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5456             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5458             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5459             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5461             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5462             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5464             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5465             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5467             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5468             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5470             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5471             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5473             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5474             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5476             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5477             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5479             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5480             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5482             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5483             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5485             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5486             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5488             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5489             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5491             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5492             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5503             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5508     Select Case index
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
5541     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5542     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5544     doc.ClearSelection2 True
5545     StartSketch "XY", Nothing, 0.0#
5546     p = LocalPoint(0.0#, 0.0#, 0.0#)
5547     q = p
5548     p(0) = p(0) - 0.01#
5549     p(1) = p(1) - 0.015#
5550     q(0) = q(0) + 0.01#
5551     q(1) = q(1) + 0.015#
5552     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5553     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5555     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5556     EndEntity
5557     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5558     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5559     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5561     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5563     doc.SketchManager.InsertSketch True
5564     Set feature = NewestFeature()
5565     Remember "0", feature
5566     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5567     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5569     doc.ClearSelection2 True
5570     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5572     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5574     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5575     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5583     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5586     doc.ClearSelection2 True
5587     StartSketch "XY", Nothing, 0.0#
5588     p = LocalPoint(0.0#, 0.0#, 0.0#)
5589     q = p
5590     p(0) = p(0) - 0.01#
5591     p(1) = p(1) - 0.015#
5592     q(0) = q(0) + 0.01#
5593     q(1) = q(1) + 0.015#
5594     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5595     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5597     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5598     EndEntity
5599     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5600     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5601     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5603     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5605     doc.SketchManager.InsertSketch True
5606     Set feature = NewestFeature()
5607     Remember "0", feature
5608     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5609     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5611     doc.ClearSelection2 True
5612     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5614     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5616     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5617     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5626     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5629     doc.ClearSelection2 True
5630     StartSketch "XZ", Nothing, 0.0#
5631     p = LocalPoint(0.02#, 0.0#, 0.0#)
5632     q = LocalPoint(0.03#, 0.0#, 0.04#)
5633     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5634     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5636     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5637     EndEntity
5638     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5639     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5640     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5642     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5644     doc.SketchManager.InsertSketch True
5645     Set feature = NewestFeature()
5646     Remember "0", feature
5647     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5650     doc.ClearSelection2 True
5651     Set feature = Ref("last")
5652     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5656     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5658     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5660     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5661     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5670     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5673     doc.ClearSelection2 True
5674     StartSketch "XZ", Nothing, 0.0#
5675     p = LocalPoint(0.02#, 0.0#, 0.0#)
5676     q = LocalPoint(0.03#, 0.0#, 0.04#)
5677     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5678     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5680     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5681     EndEntity
5682     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5683     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5684     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5686     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5688     doc.SketchManager.InsertSketch True
5689     Set feature = NewestFeature()
5690     Remember "0", feature
5691     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5692     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5694     doc.ClearSelection2 True
5695     Set feature = Ref("last")
5696     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5698     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5700     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5702     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5704     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5705     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5714     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5717     doc.ClearSelection2 True
5718     StartSketch "XY", Nothing, 0.0#
5719     p = LocalPoint(0.0#, 0.0#, 0.0#)
5720     q = p
5721     p(0) = p(0) - 0.01#
5722     p(1) = p(1) - 0.015#
5723     q(0) = q(0) + 0.01#
5724     q(1) = q(1) + 0.015#
5725     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5726     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5728     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5729     EndEntity
5730     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5731     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5732     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5734     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5736     doc.SketchManager.InsertSketch True
5737     Set feature = NewestFeature()
5738     Remember "0", feature
5739     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5740     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5742     doc.ClearSelection2 True
5743     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5745     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5747     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5748     Remember "1", feature
5749     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5752     doc.ClearSelection2 True
5753     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5754     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5756     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5757     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5766     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5769     doc.ClearSelection2 True
5770     StartSketch "XY", Nothing, 0.0#
5771     p = LocalPoint(0.0#, 0.0#, 0.0#)
5772     q = p
5773     p(0) = p(0) - 0.01#
5774     p(1) = p(1) - 0.015#
5775     q(0) = q(0) + 0.01#
5776     q(1) = q(1) + 0.015#
5777     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5778     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5780     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5781     EndEntity
5782     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5783     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5784     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5786     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5788     doc.SketchManager.InsertSketch True
5789     Set feature = NewestFeature()
5790     Remember "0", feature
5791     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5794     doc.ClearSelection2 True
5795     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5797     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5799     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5800     Remember "1", feature
5801     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5804     doc.ClearSelection2 True
5805     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5806     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5808     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5809     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5817     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5820     doc.ClearSelection2 True
5821     StartSketch "XY", Nothing, 0.0#
5822     p = LocalPoint(0.0#, 0.0#, 0.0#)
5823     q = p
5824     p(0) = p(0) - 0.01#
5825     p(1) = p(1) - 0.015#
5826     q(0) = q(0) + 0.01#
5827     q(1) = q(1) + 0.015#
5828     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5829     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5831     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5832     EndEntity
5833     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5834     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5835     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5837     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5839     doc.SketchManager.InsertSketch True
5840     Set feature = NewestFeature()
5841     Remember "0", feature
5842     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5845     doc.ClearSelection2 True
5846     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5848     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5850     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5851     Remember "1", feature
5852     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5855     doc.ClearSelection2 True
5856     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5858     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5859     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5860     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5868     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5871     doc.ClearSelection2 True
5872     StartSketch "XY", Nothing, 0.0#
5873     p = LocalPoint(0.0#, 0.0#, 0.0#)
5874     q = p
5875     p(0) = p(0) - 0.01#
5876     p(1) = p(1) - 0.015#
5877     q(0) = q(0) + 0.01#
5878     q(1) = q(1) + 0.015#
5879     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5880     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5882     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5883     EndEntity
5884     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5885     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5886     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5888     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5890     doc.SketchManager.InsertSketch True
5891     Set feature = NewestFeature()
5892     Remember "0", feature
5893     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5896     doc.ClearSelection2 True
5897     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5899     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5901     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5902     Remember "1", feature
5903     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5906     doc.ClearSelection2 True
5907     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5909     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5910     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5911     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5919     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5922     doc.ClearSelection2 True
5923     StartSketch "XY", Nothing, 0.0#
5924     p = LocalPoint(0.0#, 0.0#, 0.0#)
5925     q = p
5926     p(0) = p(0) - 0.01#
5927     p(1) = p(1) - 0.015#
5928     q(0) = q(0) + 0.01#
5929     q(1) = q(1) + 0.015#
5930     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5931     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5933     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5934     EndEntity
5935     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5936     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5937     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5939     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5941     doc.SketchManager.InsertSketch True
5942     Set feature = NewestFeature()
5943     Remember "0", feature
5944     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5947     doc.ClearSelection2 True
5948     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5950     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5952     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5953     Remember "1", feature
5954     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5957     doc.ClearSelection2 True
5958     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5959     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5961     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5962     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5963     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5973     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5976     doc.ClearSelection2 True
5977     StartSketch "XY", Nothing, 0.0#
5978     p = LocalPoint(0.0#, 0.0#, 0.0#)
5979     q = p
5980     p(0) = p(0) - 0.01#
5981     p(1) = p(1) - 0.015#
5982     q(0) = q(0) + 0.01#
5983     q(1) = q(1) + 0.015#
5984     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5985     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5987     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5988     EndEntity
5989     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5990     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5991     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5993     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5995     doc.SketchManager.InsertSketch True
5996     Set feature = NewestFeature()
5997     Remember "0", feature
5998     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6001     doc.ClearSelection2 True
6002     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6004     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6006     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6007     Remember "1", feature
6008     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6011     doc.ClearSelection2 True
6012     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6013     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6014     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
6015         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6016         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6018         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6019         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6020         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6022         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6024     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6025     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6035     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6038     doc.ClearSelection2 True
6039     StartSketch "XY", Nothing, 0.0#
6040     p = LocalPoint(0.0#, 0.0#, 0.0#)
6041     q = p
6042     p(0) = p(0) - 0.01#
6043     p(1) = p(1) - 0.015#
6044     q(0) = q(0) + 0.01#
6045     q(1) = q(1) + 0.015#
6046     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6047     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6049     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6050     EndEntity
6051     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6052     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6053     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6055     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6057     doc.SketchManager.InsertSketch True
6058     Set feature = NewestFeature()
6059     Remember "0", feature
6060     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6063     doc.ClearSelection2 True
6064     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6066     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6068     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6069     Remember "1", feature
6070     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6071     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6073     doc.ClearSelection2 True
6074     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6075     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6076     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
6077         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6078         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6080         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6081         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6082         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6084         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6086     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6087     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6095     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6098     doc.ClearSelection2 True
6099     StartSketch "XY", Nothing, 0.0#
6100     p = LocalPoint(0.0#, 0.0#, 0.0#)
6101     q = p
6102     p(0) = p(0) - 0.01#
6103     p(1) = p(1) - 0.015#
6104     q(0) = q(0) + 0.01#
6105     q(1) = q(1) + 0.015#
6106     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6107     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6109     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6110     EndEntity
6111     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6112     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6113     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6115     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6117     doc.SketchManager.InsertSketch True
6118     Set feature = NewestFeature()
6119     Remember "0", feature
6120     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6123     doc.ClearSelection2 True
6124     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6126     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6128     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6129     Remember "1", feature
6130     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6133     doc.ClearSelection2 True
6134     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6136     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6137     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6138     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6146     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6149     doc.ClearSelection2 True
6150     StartSketch "XY", Nothing, 0.0#
6151     p = LocalPoint(0.0#, 0.0#, 0.0#)
6152     q = p
6153     p(0) = p(0) - 0.01#
6154     p(1) = p(1) - 0.015#
6155     q(0) = q(0) + 0.01#
6156     q(1) = q(1) + 0.015#
6157     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6158     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6160     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6161     EndEntity
6162     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6163     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6164     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6166     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6168     doc.SketchManager.InsertSketch True
6169     Set feature = NewestFeature()
6170     Remember "0", feature
6171     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6172     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6174     doc.ClearSelection2 True
6175     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6177     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6179     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6180     Remember "1", feature
6181     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6184     doc.ClearSelection2 True
6185     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6187     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6188     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6189     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6197     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6200     doc.ClearSelection2 True
6201     StartSketch "XY", Nothing, 0.0#
6202     p = LocalPoint(0.0#, 0.0#, 0.0#)
6203     q = p
6204     p(0) = p(0) - 0.01#
6205     p(1) = p(1) - 0.015#
6206     q(0) = q(0) + 0.01#
6207     q(1) = q(1) + 0.015#
6208     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6209     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6211     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6212     EndEntity
6213     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6214     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6215     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6217     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6219     doc.SketchManager.InsertSketch True
6220     Set feature = NewestFeature()
6221     Remember "0", feature
6222     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6223     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6225     doc.ClearSelection2 True
6226     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6228     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6230     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6231     Remember "1", feature
6232     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6235     doc.ClearSelection2 True
6236     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6237     If swMajor >= 34 Then
6238         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6240         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6243         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6245     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6246     Remember "2", feature
End Sub

Private Sub Build14()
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
6289     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6292     doc.ClearSelection2 True
6293     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6294     If swMajor >= 34 Then
6295         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6297         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6300         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6302     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6303     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6311     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6314     doc.ClearSelection2 True
6315     StartSketch "XY", Nothing, 0.0#
6316     p = LocalPoint(0.0#, 0.0#, 0.0#)
6317     q = p
6318     p(0) = p(0) - 0.01#
6319     p(1) = p(1) - 0.015#
6320     q(0) = q(0) + 0.01#
6321     q(1) = q(1) + 0.015#
6322     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6323     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6325     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6326     EndEntity
6327     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6328     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6329     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6331     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6333     doc.SketchManager.InsertSketch True
6334     Set feature = NewestFeature()
6335     Remember "0", feature
6336     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6339     doc.ClearSelection2 True
6340     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6342     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6344     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6345     Remember "1", feature
6346     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6347     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6349     doc.ClearSelection2 True
6350     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6351     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6352     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6360     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6361     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6363     doc.ClearSelection2 True
6364     StartSketch "XY", Nothing, 0.0#
6365     p = LocalPoint(0.0#, 0.0#, 0.0#)
6366     q = p
6367     p(0) = p(0) - 0.01#
6368     p(1) = p(1) - 0.015#
6369     q(0) = q(0) + 0.01#
6370     q(1) = q(1) + 0.015#
6371     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6372     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6374     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6375     EndEntity
6376     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6377     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6378     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6380     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6382     doc.SketchManager.InsertSketch True
6383     Set feature = NewestFeature()
6384     Remember "0", feature
6385     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6388     doc.ClearSelection2 True
6389     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6391     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6393     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6394     Remember "1", feature
6395     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6398     doc.ClearSelection2 True
6399     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6400     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6401     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6409     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6412     doc.ClearSelection2 True
6413     StartSketch "XY", Nothing, 0.0#
6414     p = LocalPoint(0.0#, 0.0#, 0.0#)
6415     q = p
6416     p(0) = p(0) - 0.01#
6417     p(1) = p(1) - 0.015#
6418     q(0) = q(0) + 0.01#
6419     q(1) = q(1) + 0.015#
6420     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6421     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6423     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6424     EndEntity
6425     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6426     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6427     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6429     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6431     doc.SketchManager.InsertSketch True
6432     Set feature = NewestFeature()
6433     Remember "0", feature
6434     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6437     doc.ClearSelection2 True
6438     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6440     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6442     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6443     Remember "1", feature
6444     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6447     doc.ClearSelection2 True
6448     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6450     doc.InsertFeatureShell 0.0015#, False
6451     Set feature = NewestFeature()
6452     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6454     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6455     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6463     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6466     doc.ClearSelection2 True
6467     StartSketch "XY", Nothing, 0.0#
6468     p = LocalPoint(0.0#, 0.0#, 0.0#)
6469     q = p
6470     p(0) = p(0) - 0.01#
6471     p(1) = p(1) - 0.015#
6472     q(0) = q(0) + 0.01#
6473     q(1) = q(1) + 0.015#
6474     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6475     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6477     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6478     EndEntity
6479     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6480     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6481     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6483     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6485     doc.SketchManager.InsertSketch True
6486     Set feature = NewestFeature()
6487     Remember "0", feature
6488     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6491     doc.ClearSelection2 True
6492     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6494     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6496     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6497     Remember "1", feature
6498     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6501     doc.ClearSelection2 True
6502     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6504     doc.InsertFeatureShell 0.002#, False
6505     Set feature = NewestFeature()
6506     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6508     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6509     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6520     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6523     doc.ClearSelection2 True
6524     StartSketch "XY", Nothing, 0.0#
6525     p = LocalPoint(0.0#, 0.0#, 0.0#)
6526     q = LocalPoint(0.06#, 0.04#, 0.0#)
6527     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6528     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6530     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6531     EndEntity
6532     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6533     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6534     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6536     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6538     doc.SketchManager.InsertSketch True
6539     Set feature = NewestFeature()
6540     Remember "0", feature
6541     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6542     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6544     doc.ClearSelection2 True
6545     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6547     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6549     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6550     Remember "1", feature
6551     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6554     doc.ClearSelection2 True
6555     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6556     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6558     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6559     Remember "hole", feature
6560     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6561     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6563     doc.ClearSelection2 True
6564     Set axis1 = WorldAxis(1, 0, 0)
6565     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6567     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6569     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6571     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6572     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6574     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6576     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6577     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6588     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6591     doc.ClearSelection2 True
6592     StartSketch "XY", Nothing, 0.0#
6593     p = LocalPoint(0.0#, 0.0#, 0.0#)
6594     q = LocalPoint(0.06#, 0.04#, 0.0#)
6595     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6596     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6598     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6599     EndEntity
6600     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6601     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6602     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6604     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6606     doc.SketchManager.InsertSketch True
6607     Set feature = NewestFeature()
6608     Remember "0", feature
6609     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6612     doc.ClearSelection2 True
6613     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6615     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6617     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6618     Remember "1", feature
6619     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6620     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6622     doc.ClearSelection2 True
6623     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6624     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6626     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6627     Remember "hole", feature
6628     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6629     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6631     doc.ClearSelection2 True
6632     Set axis1 = WorldAxis(1, 0, 0)
6633     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6635     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6637     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6639     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6640     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6642     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6644     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6645     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6654     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6657     doc.ClearSelection2 True
6658     StartSketch "XY", Nothing, 0.0#
6659     p = LocalPoint(0.0#, 0.0#, 0.0#)
6660     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6661     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6663     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6664     EndEntity
6665     Require segment, "Sketch entity creation failed"
6666     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6668     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6670     doc.SketchManager.InsertSketch True
6671     Set feature = NewestFeature()
6672     Remember "0", feature
6673     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6676     doc.ClearSelection2 True
6677     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6679     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6681     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6682     Remember "1", feature
6683     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6684     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6686     doc.ClearSelection2 True
6687     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6688     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6690     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6691     Remember "hole", feature
6692     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6695     doc.ClearSelection2 True
6696     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6698     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6700     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6701     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6703     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6705     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6706     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6715     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6718     doc.ClearSelection2 True
6719     StartSketch "XY", Nothing, 0.0#
6720     p = LocalPoint(0.0#, 0.0#, 0.0#)
6721     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6722     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6724     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6725     EndEntity
6726     Require segment, "Sketch entity creation failed"
6727     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6729     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6731     doc.SketchManager.InsertSketch True
6732     Set feature = NewestFeature()
6733     Remember "0", feature
6734     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6737     doc.ClearSelection2 True
6738     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6740     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6742     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6743     Remember "1", feature
6744     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6747     doc.ClearSelection2 True
6748     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6749     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6751     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6752     Remember "hole", feature
6753     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6754     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6756     doc.ClearSelection2 True
6757     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6759     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6761     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6762     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6764     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6766     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6767     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6775     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6778     doc.ClearSelection2 True
6779     StartSketch "XY", Nothing, 0.0#
6780     p = LocalPoint(0.0#, 0.0#, 0.0#)
6781     q = p
6782     p(0) = p(0) - 0.01#
6783     p(1) = p(1) - 0.015#
6784     q(0) = q(0) + 0.01#
6785     q(1) = q(1) + 0.015#
6786     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6787     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6789     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6790     EndEntity
6791     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6792     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6793     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6795     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6797     doc.SketchManager.InsertSketch True
6798     Set feature = NewestFeature()
6799     Remember "0", feature
6800     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6803     doc.ClearSelection2 True
6804     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6806     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6808     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6809     Remember "1", feature
6810     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6811     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6813     doc.ClearSelection2 True
6814     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6815     p = LocalPoint(0.0#, 0.015#, 0.005#)
6816     q = p
6817     p(0) = p(0) - 0.0025#
6818     p(1) = p(1) - 0.0025#
6819     q(0) = q(0) + 0.0025#
6820     q(1) = q(1) + 0.0025#
6821     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6822     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6824     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6825     EndEntity
6826     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6827     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6828     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6830     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6832     doc.SketchManager.InsertSketch True
6833     Set feature = NewestFeature()
6834     Remember "boss_profile", feature
6835     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6838     doc.ClearSelection2 True
6839     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6841     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6843     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6844     Remember "boss", feature
6845     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6848     doc.ClearSelection2 True
6849     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6851     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6853     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6854     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6856     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6858     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6859     Remember "4", feature
End Sub

Private Sub Build24()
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
6902     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6905     doc.ClearSelection2 True
6906     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6907     p = LocalPoint(0.0#, 0.015#, 0.005#)
6908     q = p
6909     p(0) = p(0) - 0.003#
6910     p(1) = p(1) - 0.0025#
6911     q(0) = q(0) + 0.003#
6912     q(1) = q(1) + 0.0025#
6913     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6914     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6916     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6917     EndEntity
6918     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6919     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6920     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6922     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6924     doc.SketchManager.InsertSketch True
6925     Set feature = NewestFeature()
6926     Remember "boss_profile", feature
6927     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6930     doc.ClearSelection2 True
6931     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6933     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6935     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6936     Remember "boss", feature
6937     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6938     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6940     doc.ClearSelection2 True
6941     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6943     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6945     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6946     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6948     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6950     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6951     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6960     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6963     doc.ClearSelection2 True
6964     StartSketch "XY", Nothing, 0.0#
6965     p = LocalPoint(0.0#, 0.0#, 0.0#)
6966     q = LocalPoint(0.03#, 0.0#, 0.0#)
6967     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6968     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6970     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6971     EndEntity
6972     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6974     segment.ConstructionGeometry = False
6975     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6976     p = LocalPoint(0.03#, 0.0#, 0.0#)
6977     q = LocalPoint(0.04#, 0.01#, 0.0#)
6978     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6979     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6980     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6982     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6983     EndEntity
6984     Require segment, "Sketch entity creation failed"
6985     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6986     p = LocalPoint(0.04#, 0.01#, 0.0#)
6987     q = LocalPoint(0.04#, 0.03#, 0.0#)
6988     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6989     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6991     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6992     EndEntity
6993     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6995     segment.ConstructionGeometry = False
6996     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6998     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7000     doc.SketchManager.InsertSketch True
7001     Set feature = NewestFeature()
7002     Remember "path", feature
7003     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7006     doc.ClearSelection2 True
7007     StartSketch "YZ", Nothing, 0.0#
7008     p = LocalPoint(0.0#, 0.0#, 0.0#)
7009     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7010     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7012     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7013     EndEntity
7014     Require segment, "Sketch entity creation failed"
7015     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7017     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7019     doc.SketchManager.InsertSketch True
7020     Set feature = NewestFeature()
7021     Remember "profile", feature
7022     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7023     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7025     doc.ClearSelection2 True
7026     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7028     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7029     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7031     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7033     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7034     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7043     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7046     doc.ClearSelection2 True
7047     StartSketch "XY", Nothing, 0.0#
7048     p = LocalPoint(0.0#, 0.0#, 0.0#)
7049     q = LocalPoint(0.03#, 0.0#, 0.0#)
7050     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7051     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7053     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7054     EndEntity
7055     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7057     segment.ConstructionGeometry = False
7058     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7059     p = LocalPoint(0.03#, 0.0#, 0.0#)
7060     q = LocalPoint(0.04#, 0.01#, 0.0#)
7061     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7062     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7063     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7065     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7066     EndEntity
7067     Require segment, "Sketch entity creation failed"
7068     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7069     p = LocalPoint(0.04#, 0.01#, 0.0#)
7070     q = LocalPoint(0.04#, 0.03#, 0.0#)
7071     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7072     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7074     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7075     EndEntity
7076     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7078     segment.ConstructionGeometry = False
7079     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7081     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7083     doc.SketchManager.InsertSketch True
7084     Set feature = NewestFeature()
7085     Remember "path", feature
7086     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7089     doc.ClearSelection2 True
7090     StartSketch "YZ", Nothing, 0.0#
7091     p = LocalPoint(0.0#, 0.0#, 0.0#)
7092     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7093     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7095     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7096     EndEntity
7097     Require segment, "Sketch entity creation failed"
7098     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7100     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7102     doc.SketchManager.InsertSketch True
7103     Set feature = NewestFeature()
7104     Remember "profile", feature
7105     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7106     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7108     doc.ClearSelection2 True
7109     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7111     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7112     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7114     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7116     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7117     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7126     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7129     doc.ClearSelection2 True
7130     StartSketch "XY", Nothing, 0.0#
7131     p = LocalPoint(0.0#, 0.0#, 0.0#)
7132     q = p
7133     p(0) = p(0) - 0.01#
7134     p(1) = p(1) - 0.01#
7135     q(0) = q(0) + 0.01#
7136     q(1) = q(1) + 0.01#
7137     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7138     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7140     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7141     EndEntity
7142     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7143     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7144     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7146     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7148     doc.SketchManager.InsertSketch True
7149     Set feature = NewestFeature()
7150     Remember "bottom", feature
7151     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7154     doc.ClearSelection2 True
7155     StartSketch "XY", Nothing, 0.03#
7156     p = LocalPoint(0.0#, 0.0#, 0.03#)
7157     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7158     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7160     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7161     EndEntity
7162     Require segment, "Sketch entity creation failed"
7163     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7165     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7167     doc.SketchManager.InsertSketch True
7168     Set feature = NewestFeature()
7169     Remember "top", feature
7170     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7173     doc.ClearSelection2 True
7174     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7176     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7177     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7179     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7181     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7182     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7191     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7192     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7194     doc.ClearSelection2 True
7195     StartSketch "XY", Nothing, 0.0#
7196     p = LocalPoint(0.0#, 0.0#, 0.0#)
7197     q = p
7198     p(0) = p(0) - 0.01#
7199     p(1) = p(1) - 0.01#
7200     q(0) = q(0) + 0.01#
7201     q(1) = q(1) + 0.01#
7202     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7203     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7205     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7206     EndEntity
7207     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7208     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7209     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7211     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7213     doc.SketchManager.InsertSketch True
7214     Set feature = NewestFeature()
7215     Remember "bottom", feature
7216     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7219     doc.ClearSelection2 True
7220     StartSketch "XY", Nothing, 0.04#
7221     p = LocalPoint(0.0#, 0.0#, 0.04#)
7222     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7223     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7225     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7226     EndEntity
7227     Require segment, "Sketch entity creation failed"
7228     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7230     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7232     doc.SketchManager.InsertSketch True
7233     Set feature = NewestFeature()
7234     Remember "top", feature
7235     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7236     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7238     doc.ClearSelection2 True
7239     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7241     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7242     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7244     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7246     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7247     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7256     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7259     doc.ClearSelection2 True
7260     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7262     Set feature = doc.FirstFeature()
7263     Remember "0", feature
7264     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7267     doc.ClearSelection2 True
7268     StartSketch "XY", Nothing, 0.0#
7269     p = LocalPoint(0.0#, 0.0#, 0.0#)
7270     q = p
7271     p(0) = p(0) - 0.01#
7272     p(1) = p(1) - 0.015#
7273     q(0) = q(0) + 0.01#
7274     q(1) = q(1) + 0.015#
7275     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7276     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7278     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7279     EndEntity
7280     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7281     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7282     Set widthDimension = lastDimension
7283     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7285     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7287     doc.SketchManager.InsertSketch True
7288     Set feature = NewestFeature()
7289     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7290     Set widthDimension = Nothing
7291     Remember "1", feature
7292     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7293     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7295     doc.ClearSelection2 True
7296     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7298     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7300     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7301     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7303     Set display = feature.GetFirstDisplayDimension()
7304     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7306     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7307     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7316     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7319     doc.ClearSelection2 True
7320     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7322     Set feature = doc.FirstFeature()
7323     Remember "0", feature
7324     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7327     doc.ClearSelection2 True
7328     StartSketch "XY", Nothing, 0.0#
7329     p = LocalPoint(0.0#, 0.0#, 0.0#)
7330     q = p
7331     p(0) = p(0) - 0.0125#
7332     p(1) = p(1) - 0.015#
7333     q(0) = q(0) + 0.0125#
7334     q(1) = q(1) + 0.015#
7335     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7336     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7338     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7339     EndEntity
7340     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7341     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7342     Set widthDimension = lastDimension
7343     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7345     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7347     doc.SketchManager.InsertSketch True
7348     Set feature = NewestFeature()
7349     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7350     Set widthDimension = Nothing
7351     Remember "1", feature
7352     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7355     doc.ClearSelection2 True
7356     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7358     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7360     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7361     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7363     Set display = feature.GetFirstDisplayDimension()
7364     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7366     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7367     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7374     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7375     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7377     doc.ClearSelection2 True
7378     StartSketch "XY", Nothing, 0.015#
7379     p = LocalPoint(0.0#, 0.0#, 0.015#)
7380     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7381     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7383     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7384     EndEntity
7385     Require segment, "Sketch entity creation failed"
7386     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7388     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7390     doc.SketchManager.InsertSketch True
7391     Set feature = NewestFeature()
7392     Remember "0", feature
7393     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7396     doc.ClearSelection2 True
7397     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7399     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7401     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7402     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7409     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7412     doc.ClearSelection2 True
7413     StartSketch "XY", Nothing, 0.02#
7414     p = LocalPoint(0.0#, 0.0#, 0.02#)
7415     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7416     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7418     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7419     EndEntity
7420     Require segment, "Sketch entity creation failed"
7421     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7423     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7425     doc.SketchManager.InsertSketch True
7426     Set feature = NewestFeature()
7427     Remember "0", feature
7428     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7431     doc.ClearSelection2 True
7432     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7434     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7436     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7437     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7445     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7448     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7450     doc.SketchManager.Insert3DSketch True
7451     p = Array(0.0#, 0.0#, 0.0#)
7452     q = Array(0.02#, 0.0#, 0.0#)
7453     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7454     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7456     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7457     EndEntity
7458     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7460     segment.ConstructionGeometry = False
7461     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7462     p = Array(0.02#, 0.0#, 0.0#)
7463     q = Array(0.02#, 0.02#, 0.01#)
7464     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7465     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7467     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7468     EndEntity
7469     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7471     segment.ConstructionGeometry = False
7472     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7474     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7476     doc.SketchManager.Insert3DSketch True
7477     Set feature = NewestFeature()
7478     Remember "path", feature
7479     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7482     doc.ClearSelection2 True
7483     StartSketch "YZ", Nothing, 0.0#
7484     p = LocalPoint(0.0#, 0.0#, 0.0#)
7485     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7486     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7488     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7489     EndEntity
7490     Require segment, "Sketch entity creation failed"
7491     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7493     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7495     doc.SketchManager.InsertSketch True
7496     Set feature = NewestFeature()
7497     Remember "profile", feature
7498     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7501     doc.ClearSelection2 True
7502     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7504     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7505     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7507     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7509     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7510     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7518     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7521     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7523     doc.SketchManager.Insert3DSketch True
7524     p = Array(0.0#, 0.0#, 0.0#)
7525     q = Array(0.02#, 0.0#, 0.0#)
7526     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7527     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7529     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7530     EndEntity
7531     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7533     segment.ConstructionGeometry = False
7534     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7535     p = Array(0.02#, 0.0#, 0.0#)
7536     q = Array(0.02#, 0.02#, 0.015#)
7537     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7538     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7540     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7541     EndEntity
7542     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7544     segment.ConstructionGeometry = False
7545     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7547     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7549     doc.SketchManager.Insert3DSketch True
7550     Set feature = NewestFeature()
7551     Remember "path", feature
7552     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7555     doc.ClearSelection2 True
7556     StartSketch "YZ", Nothing, 0.0#
7557     p = LocalPoint(0.0#, 0.0#, 0.0#)
7558     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7559     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7561     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7562     EndEntity
7563     Require segment, "Sketch entity creation failed"
7564     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7566     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7568     doc.SketchManager.InsertSketch True
7569     Set feature = NewestFeature()
7570     Remember "profile", feature
7571     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7574     doc.ClearSelection2 True
7575     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7577     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7578     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7580     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7582     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7583     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7592     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7595     doc.ClearSelection2 True
7596     StartSketch "XY", Nothing, 0.0#
7597     p = LocalPoint(0.0#, 0.0#, 0.0#)
7598     q = p
7599     p(0) = p(0) - 0.01#
7600     p(1) = p(1) - 0.015#
7601     q(0) = q(0) + 0.01#
7602     q(1) = q(1) + 0.015#
7603     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7604     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7606     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7607     EndEntity
7608     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7609     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7610     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7612     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7614     doc.SketchManager.InsertSketch True
7615     Set feature = NewestFeature()
7616     Remember "0", feature
7617     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7620     doc.ClearSelection2 True
7621     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7623     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7625     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7626     Remember "1", feature
7627     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7630     doc.ClearSelection2 True
7631     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7633     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7635     doc.GraphicsRedraw2
7636     Set feature = lastFeature
7637     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7646     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7649     doc.ClearSelection2 True
7650     StartSketch "XY", Nothing, 0.0#
7651     p = LocalPoint(0.0#, 0.0#, 0.0#)
7652     q = p
7653     p(0) = p(0) - 0.01#
7654     p(1) = p(1) - 0.015#
7655     q(0) = q(0) + 0.01#
7656     q(1) = q(1) + 0.015#
7657     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7658     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7660     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7661     EndEntity
7662     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7663     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7664     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7666     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7668     doc.SketchManager.InsertSketch True
7669     Set feature = NewestFeature()
7670     Remember "0", feature
7671     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7672     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7674     doc.ClearSelection2 True
7675     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7677     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7679     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7680     Remember "1", feature
7681     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7684     doc.ClearSelection2 True
7685     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7687     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7689     doc.GraphicsRedraw2
7690     Set feature = lastFeature
7691     Remember "2", feature
7692     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7695     doc.ClearSelection2 True
7696     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7698     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7700     doc.GraphicsRedraw2
7701     Set feature = lastFeature
7702     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7709     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7712     doc.ClearSelection2 True
7713     StartSketch "XY", Nothing, 0.0#
7714     p = LocalPoint(0.0#, 0.0#, 0.0#)
7715     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7716     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7718     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7719     EndEntity
7720     Require segment, "Sketch entity creation failed"
7721     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7723     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7725     doc.SketchManager.InsertSketch True
7726     Set feature = NewestFeature()
7727     Remember "0", feature
7728     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7731     doc.ClearSelection2 True
7732     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7734     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7736     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7737     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7745     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7748     doc.ClearSelection2 True
7749     StartSketch "XY", Nothing, 0.0#
7750     p = LocalPoint(0.0#, 0.0#, 0.0#)
7751     q = LocalPoint(0.1#, 0.06#, 0.0#)
7752     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7753     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7755     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7756     EndEntity
7757     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7758     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7759     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7761     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7763     doc.SketchManager.InsertSketch True
7764     Set feature = NewestFeature()
7765     Remember "0", feature
7766     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7769     doc.ClearSelection2 True
7770     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7771     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7779     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7782     doc.ClearSelection2 True
7783     StartSketch "XY", Nothing, 0.0#
7784     p = LocalPoint(0.0#, 0.0#, 0.0#)
7785     q = LocalPoint(0.1#, 0.06#, 0.0#)
7786     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7787     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7789     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7790     EndEntity
7791     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7792     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7793     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7795     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7797     doc.SketchManager.InsertSketch True
7798     Set feature = NewestFeature()
7799     Remember "0", feature
7800     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7803     doc.ClearSelection2 True
7804     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7805     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7814     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7817     doc.ClearSelection2 True
7818     StartSketch "XY", Nothing, 0.0#
7819     p = LocalPoint(0.0#, 0.0#, 0.0#)
7820     q = LocalPoint(0.1#, 0.06#, 0.0#)
7821     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7822     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7824     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7825     EndEntity
7826     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7827     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7828     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7830     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7832     doc.SketchManager.InsertSketch True
7833     Set feature = NewestFeature()
7834     Remember "0", feature
7835     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7838     doc.ClearSelection2 True
7839     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7840     Remember "1", feature
7841     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7842     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7844     doc.ClearSelection2 True
7845     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7846     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7847     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7856     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7857     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7859     doc.ClearSelection2 True
7860     StartSketch "XY", Nothing, 0.0#
7861     p = LocalPoint(0.0#, 0.0#, 0.0#)
7862     q = LocalPoint(0.1#, 0.06#, 0.0#)
7863     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7864     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7866     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7867     EndEntity
7868     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7869     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7870     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7872     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7874     doc.SketchManager.InsertSketch True
7875     Set feature = NewestFeature()
7876     Remember "0", feature
7877     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7878     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7880     doc.ClearSelection2 True
7881     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7882     Remember "1", feature
7883     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7886     doc.ClearSelection2 True
7887     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7888     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7889     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7898     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7901     doc.ClearSelection2 True
7902     StartSketch "XY", Nothing, 0.0#
7903     p = LocalPoint(0.0#, 0.0#, 0.0#)
7904     q = LocalPoint(0.1#, 0.06#, 0.0#)
7905     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7906     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7908     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7909     EndEntity
7910     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7911     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7912     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7914     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7916     doc.SketchManager.InsertSketch True
7917     Set feature = NewestFeature()
7918     Remember "0", feature
7919     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7922     doc.ClearSelection2 True
7923     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7924     Remember "1", feature
7925     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7928     doc.ClearSelection2 True
7929     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7930     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7931     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7940     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7943     doc.ClearSelection2 True
7944     StartSketch "XY", Nothing, 0.0#
7945     p = LocalPoint(0.0#, 0.0#, 0.0#)
7946     q = LocalPoint(0.1#, 0.06#, 0.0#)
7947     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7948     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7950     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7951     EndEntity
7952     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7953     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7954     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7956     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7958     doc.SketchManager.InsertSketch True
7959     Set feature = NewestFeature()
7960     Remember "0", feature
7961     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7964     doc.ClearSelection2 True
7965     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7966     Remember "1", feature
7967     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7970     doc.ClearSelection2 True
7971     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7972     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7973     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7982     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7985     doc.ClearSelection2 True
7986     StartSketch "XY", Nothing, 0.0#
7987     p = LocalPoint(0.0#, 0.0#, 0.0#)
7988     q = LocalPoint(0.1#, 0.06#, 0.0#)
7989     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7990     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7992     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7993     EndEntity
7994     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7995     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7996     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7998     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8000     doc.SketchManager.InsertSketch True
8001     Set feature = NewestFeature()
8002     Remember "0", feature
8003     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8006     doc.ClearSelection2 True
8007     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8008     Remember "1", feature
8009     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8012     doc.ClearSelection2 True
8013     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8014     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
8015     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8025     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8028     doc.ClearSelection2 True
8029     StartSketch "XY", Nothing, 0.0#
8030     p = LocalPoint(0.0#, 0.0#, 0.0#)
8031     q = LocalPoint(0.1#, 0.06#, 0.0#)
8032     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8033     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8035     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8036     EndEntity
8037     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8038     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8039     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8041     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8043     doc.SketchManager.InsertSketch True
8044     Set feature = NewestFeature()
8045     Remember "0", feature
8046     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8049     doc.ClearSelection2 True
8050     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8051     Remember "1", feature
8052     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8055     doc.ClearSelection2 True
8056     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8057     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8058     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8059     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8069     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8072     doc.ClearSelection2 True
8073     StartSketch "XY", Nothing, 0.0#
8074     p = LocalPoint(0.0#, 0.0#, 0.0#)
8075     q = LocalPoint(0.1#, 0.06#, 0.0#)
8076     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8077     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8079     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8080     EndEntity
8081     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8082     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8083     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8085     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8087     doc.SketchManager.InsertSketch True
8088     Set feature = NewestFeature()
8089     Remember "0", feature
8090     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8093     doc.ClearSelection2 True
8094     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8095     Remember "1", feature
8096     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8099     doc.ClearSelection2 True
8100     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8101     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8102     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8103     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8112     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8113     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8115     doc.ClearSelection2 True
8116     StartSketch "XY", Nothing, 0.0#
8117     p = LocalPoint(0.0#, 0.0#, 0.0#)
8118     q = LocalPoint(0.1#, 0.06#, 0.0#)
8119     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8120     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8122     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8123     EndEntity
8124     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8125     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8126     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8128     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8130     doc.SketchManager.InsertSketch True
8131     Set feature = NewestFeature()
8132     Remember "0", feature
8133     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8134     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8136     doc.ClearSelection2 True
8137     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8138     Remember "1", feature
8139     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8142     doc.ClearSelection2 True
8143     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8144     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8145     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8158     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8159     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8161     doc.ClearSelection2 True
8162     StartSketch "XY", Nothing, 0.0#
8163     p = LocalPoint(0.0#, 0.0#, 0.0#)
8164     q = LocalPoint(0.1#, 0.06#, 0.0#)
8165     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8166     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8168     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8169     EndEntity
8170     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8171     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8172     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8174     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8176     doc.SketchManager.InsertSketch True
8177     Set feature = NewestFeature()
8178     Remember "0", feature
8179     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8182     doc.ClearSelection2 True
8183     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8184     Remember "1", feature
8185     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8188     doc.ClearSelection2 True
8189     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8190     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8191     Set flangeEdges(0) = segment
8192     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8193     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8194     Set flangeEdges(1) = segment
8195     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8196     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8197     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8198     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8207     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8208     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8210     doc.ClearSelection2 True
8211     StartSketch "XY", Nothing, 0.0#
8212     p = LocalPoint(0.0#, 0.0#, 0.0#)
8213     q = LocalPoint(0.1#, 0.06#, 0.0#)
8214     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8215     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8217     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8218     EndEntity
8219     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8220     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8221     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8223     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8225     doc.SketchManager.InsertSketch True
8226     Set feature = NewestFeature()
8227     Remember "0", feature
8228     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8231     doc.ClearSelection2 True
8232     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8233     Remember "1", feature
8234     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8237     doc.ClearSelection2 True
8238     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8239     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8240     Set flangeEdges(0) = segment
8241     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8242     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8243     Set flangeEdges(1) = segment
8244     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8245     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8246     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8247     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8256     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8259     doc.ClearSelection2 True
8260     StartSketch "XY", Nothing, 0.0#
8261     p = LocalPoint(0.0#, 0.0#, 0.0#)
8262     q = LocalPoint(0.1#, 0.06#, 0.0#)
8263     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8264     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8266     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8267     EndEntity
8268     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8269     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8270     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8272     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8274     doc.SketchManager.InsertSketch True
8275     Set feature = NewestFeature()
8276     Remember "0", feature
8277     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8278     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8280     doc.ClearSelection2 True
8281     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8282     Remember "1", feature
8283     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8286     doc.ClearSelection2 True
8287     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8288     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8289     Set flangeEdges(0) = segment
8290     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8291     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8292     Set flangeEdges(1) = segment
8293     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8294     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8295     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8296     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8305     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8308     doc.ClearSelection2 True
8309     StartSketch "XY", Nothing, 0.0#
8310     p = LocalPoint(0.0#, 0.0#, 0.0#)
8311     q = LocalPoint(0.1#, 0.06#, 0.0#)
8312     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8313     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8315     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8316     EndEntity
8317     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8318     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8319     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8321     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8323     doc.SketchManager.InsertSketch True
8324     Set feature = NewestFeature()
8325     Remember "0", feature
8326     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8329     doc.ClearSelection2 True
8330     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8331     Remember "1", feature
8332     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8335     doc.ClearSelection2 True
8336     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8337     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8338     Set flangeEdges(0) = segment
8339     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8340     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8341     Set flangeEdges(1) = segment
8342     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8343     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8344     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8345     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8354     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8357     doc.ClearSelection2 True
8358     StartSketch "XY", Nothing, 0.0#
8359     p = LocalPoint(0.0#, 0.0#, 0.0#)
8360     q = LocalPoint(0.1#, 0.06#, 0.0#)
8361     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8362     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8364     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8365     EndEntity
8366     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8367     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8368     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8370     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8372     doc.SketchManager.InsertSketch True
8373     Set feature = NewestFeature()
8374     Remember "0", feature
8375     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8378     doc.ClearSelection2 True
8379     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8380     Remember "1", feature
8381     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8384     doc.ClearSelection2 True
8385     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8386     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8387     Set flangeEdges(0) = segment
8388     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8389     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8390     Set flangeEdges(1) = segment
8391     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8392     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8393     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8394     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8403     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8404     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8406     doc.ClearSelection2 True
8407     StartSketch "XY", Nothing, 0.0#
8408     p = LocalPoint(0.0#, 0.0#, 0.0#)
8409     q = LocalPoint(0.1#, 0.06#, 0.0#)
8410     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8411     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8413     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8414     EndEntity
8415     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8416     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8417     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8419     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8421     doc.SketchManager.InsertSketch True
8422     Set feature = NewestFeature()
8423     Remember "0", feature
8424     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8425     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8427     doc.ClearSelection2 True
8428     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8429     Remember "1", feature
8430     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8431     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8433     doc.ClearSelection2 True
8434     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8435     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8436     Set flangeEdges(0) = segment
8437     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8438     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8439     Set flangeEdges(1) = segment
8440     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8441     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8442     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8443     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8452     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8453     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8455     doc.ClearSelection2 True
8456     StartSketch "XY", Nothing, 0.0#
8457     p = LocalPoint(0.0#, 0.0#, 0.0#)
8458     q = LocalPoint(0.1#, 0.06#, 0.0#)
8459     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8460     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8462     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8463     EndEntity
8464     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8465     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8466     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8468     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8470     doc.SketchManager.InsertSketch True
8471     Set feature = NewestFeature()
8472     Remember "0", feature
8473     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8474     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8476     doc.ClearSelection2 True
8477     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8478     Remember "1", feature
8479     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8482     doc.ClearSelection2 True
8483     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8484     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8485     Remember "2", feature
8486     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8487     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8489     doc.ClearSelection2 True
8490     p = Array(0.05#, 0.06#, 0.022#)
8491     p(2) = FlangeTop(p(2), 2, 1)
8492     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8493     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8502     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8503     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8505     doc.ClearSelection2 True
8506     StartSketch "XY", Nothing, 0.0#
8507     p = LocalPoint(0.0#, 0.0#, 0.0#)
8508     q = LocalPoint(0.1#, 0.06#, 0.0#)
8509     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8510     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8512     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8513     EndEntity
8514     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8515     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8516     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8518     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8520     doc.SketchManager.InsertSketch True
8521     Set feature = NewestFeature()
8522     Remember "0", feature
8523     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8524     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8526     doc.ClearSelection2 True
8527     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8528     Remember "1", feature
8529     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8530     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8532     doc.ClearSelection2 True
8533     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8534     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8535     Remember "2", feature
8536     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8539     doc.ClearSelection2 True
8540     p = Array(0.05#, 0.06#, 0.022#)
8541     p(2) = FlangeTop(p(2), 2, 1)
8542     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8543     Remember "3", feature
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
8564     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8565     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8567     doc.ClearSelection2 True
8568     StartSketch "XY", Nothing, 0.0#
8569     p = LocalPoint(0.0#, 0.0#, 0.0#)
8570     q = LocalPoint(0.1#, 0.06#, 0.0#)
8571     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8572     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8574     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8575     EndEntity
8576     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8577     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8578     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8580     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8582     doc.SketchManager.InsertSketch True
8583     Set feature = NewestFeature()
8584     Remember "0", feature
8585     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8586     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8588     doc.ClearSelection2 True
8589     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8590     Remember "1", feature
8591     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8594     doc.ClearSelection2 True
8595     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8596     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8597     Remember "2", feature
8598     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8601     doc.ClearSelection2 True
8602     p = Array(0.05#, 0.06#, 0.022#)
8603     p(2) = FlangeTop(p(2), 2, 1)
8604     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8605     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8614     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8617     doc.ClearSelection2 True
8618     StartSketch "XY", Nothing, 0.0#
8619     p = LocalPoint(0.0#, 0.0#, 0.0#)
8620     q = LocalPoint(0.1#, 0.06#, 0.0#)
8621     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8622     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8624     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8625     EndEntity
8626     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8627     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8628     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8630     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8632     doc.SketchManager.InsertSketch True
8633     Set feature = NewestFeature()
8634     Remember "0", feature
8635     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8638     doc.ClearSelection2 True
8639     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8640     Remember "1", feature
8641     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8644     doc.ClearSelection2 True
8645     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8646     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8647     Remember "2", feature
8648     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8651     doc.ClearSelection2 True
8652     p = Array(0.05#, 0.06#, 0.022#)
8653     p(2) = FlangeTop(p(2), 2, 1)
8654     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8655     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8664     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8667     doc.ClearSelection2 True
8668     StartSketch "XY", Nothing, 0.0#
8669     p = LocalPoint(0.0#, 0.0#, 0.0#)
8670     q = LocalPoint(0.1#, 0.06#, 0.0#)
8671     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8672     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8674     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8675     EndEntity
8676     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8677     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8678     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8680     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8682     doc.SketchManager.InsertSketch True
8683     Set feature = NewestFeature()
8684     Remember "0", feature
8685     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8688     doc.ClearSelection2 True
8689     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8690     Remember "1", feature
8691     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8692     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8694     doc.ClearSelection2 True
8695     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8696     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8697     Set flangeEdges(0) = segment
8698     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8699     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8700     Set flangeEdges(1) = segment
8701     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8702     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8703     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8704     Remember "2", feature
8705     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8708     doc.ClearSelection2 True
8709     Set feature = FoldedFlatPattern()
8710     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8719     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8722     doc.ClearSelection2 True
8723     StartSketch "XY", Nothing, 0.0#
8724     p = LocalPoint(0.0#, 0.0#, 0.0#)
8725     q = LocalPoint(0.1#, 0.06#, 0.0#)
8726     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8727     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8729     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8730     EndEntity
8731     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8732     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8733     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8735     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8737     doc.SketchManager.InsertSketch True
8738     Set feature = NewestFeature()
8739     Remember "0", feature
8740     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8743     doc.ClearSelection2 True
8744     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8745     Remember "1", feature
8746     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8749     doc.ClearSelection2 True
8750     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8751     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8752     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8761     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8762     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8764     doc.ClearSelection2 True
8765     StartSketch "XY", Nothing, 0.0#
8766     p = LocalPoint(0.0#, 0.0#, 0.0#)
8767     q = LocalPoint(0.1#, 0.06#, 0.0#)
8768     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8769     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8771     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8772     EndEntity
8773     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8774     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8775     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8777     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8779     doc.SketchManager.InsertSketch True
8780     Set feature = NewestFeature()
8781     Remember "0", feature
8782     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8785     doc.ClearSelection2 True
8786     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8787     Remember "1", feature
8788     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8791     doc.ClearSelection2 True
8792     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8793     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8794     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8803     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8804     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8806     doc.ClearSelection2 True
8807     StartSketch "XY", Nothing, 0.0#
8808     p = LocalPoint(0.0#, 0.0#, 0.0#)
8809     q = LocalPoint(0.1#, 0.06#, 0.0#)
8810     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8811     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8813     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8814     EndEntity
8815     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8816     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8817     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8819     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8821     doc.SketchManager.InsertSketch True
8822     Set feature = NewestFeature()
8823     Remember "0", feature
8824     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8825     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8827     doc.ClearSelection2 True
8828     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8829     Remember "1", feature
8830     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8833     doc.ClearSelection2 True
8834     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8835     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8836     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8845     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8848     doc.ClearSelection2 True
8849     StartSketch "XY", Nothing, 0.0#
8850     p = LocalPoint(0.0#, 0.0#, 0.0#)
8851     q = LocalPoint(0.1#, 0.06#, 0.0#)
8852     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8853     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8855     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8856     EndEntity
8857     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8858     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8859     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8861     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8863     doc.SketchManager.InsertSketch True
8864     Set feature = NewestFeature()
8865     Remember "0", feature
8866     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8869     doc.ClearSelection2 True
8870     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8871     Remember "1", feature
8872     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8875     doc.ClearSelection2 True
8876     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8877     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8878     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8886     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8887     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8889     doc.ClearSelection2 True
8890     StartSketch "XY", Nothing, 0.0#
8891     p = LocalPoint(0.0#, 0.0#, 0.0#)
8892     q = LocalPoint(0.1#, 0.06#, 0.0#)
8893     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8894     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8896     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8897     EndEntity
8898     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8899     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8900     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8902     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8904     doc.SketchManager.InsertSketch True
8905     Set feature = NewestFeature()
8906     Remember "0", feature
8907     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8910     doc.ClearSelection2 True
8911     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8912     Remember "1", feature
8913     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8916     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8918     doc.ClearSelection2 True
8919     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8920     Set feature = BreakCornerFeature(0.003#)
8921     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8929     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8930     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8932     doc.ClearSelection2 True
8933     StartSketch "XY", Nothing, 0.0#
8934     p = LocalPoint(0.0#, 0.0#, 0.0#)
8935     q = LocalPoint(0.1#, 0.06#, 0.0#)
8936     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8937     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8939     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8940     EndEntity
8941     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8942     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8943     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8945     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8947     doc.SketchManager.InsertSketch True
8948     Set feature = NewestFeature()
8949     Remember "0", feature
8950     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8951     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8953     doc.ClearSelection2 True
8954     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8955     Remember "1", feature
8956     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8959     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8961     doc.ClearSelection2 True
8962     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8963     Set feature = BreakCornerFeature(0.005#)
8964     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8972     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8975     doc.ClearSelection2 True
8976     StartSketch "XY", Nothing, 0.0#
8977     p = LocalPoint(0.0#, 0.0#, 0.0#)
8978     q = LocalPoint(0.1#, 0.06#, 0.0#)
8979     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8980     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8982     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8983     EndEntity
8984     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8985     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8986     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8988     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8990     doc.SketchManager.InsertSketch True
8991     Set feature = NewestFeature()
8992     Remember "0", feature
8993     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8996     doc.ClearSelection2 True
8997     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8998     Remember "1", feature
8999     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9000     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9002     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9004     doc.ClearSelection2 True
9005     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9006     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9007     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9008     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9009     Set feature = BreakCornerFeature(0.003#)
9010     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9019     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9020     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9022     doc.ClearSelection2 True
9023     StartSketch "XY", Nothing, 0.0#
9024     p = LocalPoint(0.0#, 0.0#, 0.0#)
9025     q = LocalPoint(0.1#, 0.06#, 0.0#)
9026     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9027     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9029     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9030     EndEntity
9031     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9032     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9033     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9035     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9037     doc.SketchManager.InsertSketch True
9038     Set feature = NewestFeature()
9039     Remember "0", feature
9040     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9041     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9043     doc.ClearSelection2 True
9044     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9045     Remember "1", feature
9046     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9049     doc.ClearSelection2 True
9050     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9051     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9053     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9054     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9065     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9066     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9068     doc.ClearSelection2 True
9069     StartSketch "XY", Nothing, 0.0#
9070     p = LocalPoint(0.0#, 0.0#, 0.0#)
9071     q = LocalPoint(0.1#, 0.06#, 0.0#)
9072     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9073     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9075     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9076     EndEntity
9077     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9078     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9079     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9081     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9083     doc.SketchManager.InsertSketch True
9084     Set feature = NewestFeature()
9085     Remember "0", feature
9086     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9089     doc.ClearSelection2 True
9090     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9091     Remember "1", feature
9092     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9095     doc.ClearSelection2 True
9096     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9097     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9099     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9100     Remember "hole", feature
9101     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9104     doc.ClearSelection2 True
9105     Set axis1 = WorldAxis(1, 0, 0)
9106     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9108     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9110     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9112     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9113     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9115     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9117     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9118     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9129     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9132     doc.ClearSelection2 True
9133     StartSketch "XY", Nothing, 0.0#
9134     p = LocalPoint(0.0#, 0.0#, 0.0#)
9135     q = LocalPoint(0.1#, 0.06#, 0.0#)
9136     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9137     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9139     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9140     EndEntity
9141     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9142     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9143     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9145     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9147     doc.SketchManager.InsertSketch True
9148     Set feature = NewestFeature()
9149     Remember "0", feature
9150     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9153     doc.ClearSelection2 True
9154     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9155     Remember "1", feature
9156     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9159     doc.ClearSelection2 True
9160     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9161     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9163     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9164     Remember "hole", feature
9165     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9166     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9168     doc.ClearSelection2 True
9169     Set axis1 = WorldAxis(1, 0, 0)
9170     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9172     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9174     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9176     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9177     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9179     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9181     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9182     Remember "pattern", feature
9183     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9184     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9186     doc.ClearSelection2 True
9187     Set feature = ReferencePlane("YZ", 0.05#)
9188     Remember "4", feature
9189     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9192     doc.ClearSelection2 True
9193     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9195     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9197     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9198     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9200     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9201     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9203     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9205     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9206     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
9244     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9247     doc.ClearSelection2 True
9248     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9249     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9251     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9252     Remember "hole", feature
9253     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9256     doc.ClearSelection2 True
9257     Set axis1 = WorldAxis(1, 0, 0)
9258     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9260     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9262     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9264     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9265     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9267     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9269     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9270     Remember "pattern", feature
9271     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9274     doc.ClearSelection2 True
9275     Set feature = ReferencePlane("YZ", 0.05#)
9276     Remember "4", feature
9277     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9278     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9280     doc.ClearSelection2 True
9281     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9283     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9285     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9286     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9288     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9289     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9291     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9293     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9294     Remember "5", feature
9295     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9298     doc.ClearSelection2 True
9299     Set feature = FoldedFlatPattern()
9300     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9306     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9309     doc.ClearSelection2 True
9310     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9311     Set feature = InsertComponent("P01a", "block", transform, True)
9312     Remember "0", feature
9313     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9316     doc.ClearSelection2 True
9317     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9318     Set feature = InsertComponent("P02a", "ring", transform, False)
9319     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9325     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9328     doc.ClearSelection2 True
9329     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9330     Set feature = InsertComponent("P01a", "block", transform, True)
9331     Remember "0", feature
9332     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9335     doc.ClearSelection2 True
9336     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9337     Set feature = InsertComponent("P02a", "ring", transform, False)
9338     Remember "1", feature
9339     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9342     doc.ClearSelection2 True
9343     Set feature = components("block")
9344     Ground feature, False
9345     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9351     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9354     doc.ClearSelection2 True
9355     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9356     Set feature = InsertComponent("P01a", "block", transform, True)
9357     Remember "0", feature
9358     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9361     doc.ClearSelection2 True
9362     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9363     Set feature = InsertComponent("P02a", "ring", transform, False)
9364     Remember "1", feature
9365     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9368     doc.ClearSelection2 True
9369     Set feature = components("ring")
9370     Ground feature, True
9371     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9377     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9378     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9380     doc.ClearSelection2 True
9381     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9382     Set feature = InsertComponent("P01a", "block", transform, True)
9383     Remember "0", feature
9384     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9385     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9387     doc.ClearSelection2 True
9388     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9389     Set feature = InsertComponent("P02a", "ring", transform, False)
9390     Remember "1", feature
9391     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9392     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9394     doc.ClearSelection2 True
9395     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9397     feature.Visible = 0
9398     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9404     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9407     doc.ClearSelection2 True
9408     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9409     Set feature = InsertComponent("P01a", "block", transform, True)
9410     Remember "0", feature
9411     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9414     doc.ClearSelection2 True
9415     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9416     Set feature = InsertComponent("P02a", "ring", transform, False)
9417     Remember "1", feature
9418     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9419     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9421     doc.ClearSelection2 True
9422     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9424     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9425     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9431     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9432     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9434     doc.ClearSelection2 True
9435     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9436     Set feature = InsertComponent("P01a", "block", transform, True)
9437     Remember "0", feature
9438     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9441     doc.ClearSelection2 True
9442     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9443     Set feature = InsertComponent("P02a", "ring", transform, False)
9444     Remember "1", feature
9445     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9448     doc.ClearSelection2 True
9449     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9451     doc.ClearSelection2 True
9452     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9453     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9454     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9455     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9461     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9464     doc.ClearSelection2 True
9465     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9466     Set feature = InsertComponent("P01a", "block", transform, True)
9467     Remember "0", feature
9468     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9471     doc.ClearSelection2 True
9472     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9473     Set feature = InsertComponent("P02a", "ring", transform, False)
9474     Remember "1", feature
9475     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9478     doc.ClearSelection2 True
9479     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9481     doc.ClearSelection2 True
9482     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9483     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9484     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9485     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
9491     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9494     doc.ClearSelection2 True
9495     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9496     Set feature = InsertComponent("P01a", "block", transform, True)
9497     Remember "0", feature
9498     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9501     doc.ClearSelection2 True
9502     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9503     Set feature = InsertComponent("P02a", "ring", transform, False)
9504     Remember "1", feature
9505     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9508     doc.ClearSelection2 True
9509     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9511     doc.ClearSelection2 True
9512     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9513     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9514     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9515     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
9521     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9524     doc.ClearSelection2 True
9525     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9526     Set feature = InsertComponent("P01a", "block", transform, True)
9527     Remember "0", feature
9528     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9531     doc.ClearSelection2 True
9532     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9533     Set feature = InsertComponent("P02a", "ring", transform, False)
9534     Remember "1", feature
9535     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9538     doc.ClearSelection2 True
9539     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9541     doc.ClearSelection2 True
9542     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9543     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9544     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9545     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
9551     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9554     doc.ClearSelection2 True
9555     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9556     Set feature = InsertComponent("P01a", "block", transform, True)
9557     Remember "0", feature
9558     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9561     doc.ClearSelection2 True
9562     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9563     Set feature = InsertComponent("P02a", "ring", transform, False)
9564     Remember "1", feature
9565     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9568     doc.ClearSelection2 True
9569     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9571     doc.ClearSelection2 True
9572     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9573     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9574     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
9575     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
9581     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9584     doc.ClearSelection2 True
9585     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9586     Set feature = InsertComponent("P01a", "block", transform, True)
9587     Remember "0", feature
9588     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9591     doc.ClearSelection2 True
9592     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9593     Set feature = InsertComponent("P02a", "ring", transform, False)
9594     Remember "1", feature
9595     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9598     doc.ClearSelection2 True
9599     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9601     doc.ClearSelection2 True
9602     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9603     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9604     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9605     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9611     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9614     doc.ClearSelection2 True
9615     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9616     Set feature = InsertComponent("P03a", "P03a", transform, True)
9617     Remember "0", feature
9618     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9621     doc.ClearSelection2 True
9622     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9623     Set feature = InsertComponent("P16a", "P16a", transform, False)
9624     Remember "1", feature
9625     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9626     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9628     doc.ClearSelection2 True
9629     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9631     doc.ClearSelection2 True
9632     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9633     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9634     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9635     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9637     doc.ClearSelection2 True
9638     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9639     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9640     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9641     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9647     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9650     doc.ClearSelection2 True
9651     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9652     Set feature = InsertComponent("P03a", "P03a", transform, True)
9653     Remember "0", feature
9654     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9657     doc.ClearSelection2 True
9658     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9659     Set feature = InsertComponent("P16a", "P16a", transform, False)
9660     Remember "1", feature
9661     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9664     doc.ClearSelection2 True
9665     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9667     doc.ClearSelection2 True
9668     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9669     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9670     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9671     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9673     doc.ClearSelection2 True
9674     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9675     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9676     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9677     Remember "2", feature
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
9689     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9692     doc.ClearSelection2 True
9693     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9694     Set feature = InsertComponent("P01a", "P01a", transform, True)
9695     Remember "0", feature
9696     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9697     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9699     doc.ClearSelection2 True
9700     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9701     Set feature = InsertComponent("P16a", "P16a", transform, False)
9702     Remember "1", feature
9703     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9706     doc.ClearSelection2 True
9707     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9708     tangentTry = 0
9709     tangentAlign = 1
9710     tangentLog = ""
9711     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9713         doc.ClearSelection2 True
9714         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9715         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9716         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9717         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9718         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9719         If tangentOk Then Exit Do
9720         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9721         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9723         doc.EditUndo2 1
9724         tangentAlign = 1 - tangentAlign
9725         tangentTry = tangentTry + 1
    Loop
9727     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9728     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9729     Remember "2", feature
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
9741     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9744     doc.ClearSelection2 True
9745     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9746     Set feature = InsertComponent("P01a", "P01a", transform, True)
9747     Remember "0", feature
9748     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9749     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9751     doc.ClearSelection2 True
9752     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9753     Set feature = InsertComponent("P16a", "P16a", transform, False)
9754     Remember "1", feature
9755     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9756     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9758     doc.ClearSelection2 True
9759     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9760     tangentTry = 0
9761     tangentAlign = 0
9762     tangentLog = ""
9763     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9765         doc.ClearSelection2 True
9766         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9767         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9768         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9769         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9770         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9771         If tangentOk Then Exit Do
9772         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9773         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9775         doc.EditUndo2 1
9776         tangentAlign = 1 - tangentAlign
9777         tangentTry = tangentTry + 1
    Loop
9779     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9780     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9781     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9790     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9791     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9793     doc.ClearSelection2 True
9794     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9795     Set feature = InsertComponent("P01a", "block", transform, True)
9796     Remember "0", feature
9797     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9800     doc.ClearSelection2 True
9801     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9802     Set feature = InsertComponent("P02a", "ring", transform, False)
9803     Remember "1", feature
9804     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9807     doc.ClearSelection2 True
9808     Set axis1 = WorldAxis(1, 0, 0)
9809     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9811     doc.ClearSelection2 True
9812     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9814     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9816     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9818     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9820     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9822     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9824     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9825     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
9848     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9851     doc.ClearSelection2 True
9852     Set axis1 = WorldAxis(1, 0, 0)
9853     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9855     doc.ClearSelection2 True
9856     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9858     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9860     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9862     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9864     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9866     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9868     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9869     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
9875     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9876     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9878     doc.ClearSelection2 True
9879     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9880     Set feature = InsertComponent("P01a", "block", transform, True)
9881     Remember "0", feature
9882     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9885     doc.ClearSelection2 True
9886     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9887     Set feature = InsertComponent("P02a", "ring", transform, False)
9888     Remember "1", feature
9889     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9892     doc.ClearSelection2 True
9893     AddConfigurationState "second", Array("ring"), "master"
9894     Set feature = lastFeature
9895     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9901     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9902     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9904     doc.ClearSelection2 True
9905     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9906     Set feature = InsertComponent("P01a", "block", transform, True)
9907     Remember "0", feature
9908     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9909     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9911     doc.ClearSelection2 True
9912     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9913     Set feature = InsertComponent("P02a", "ring", transform, False)
9914     Remember "1", feature
9915     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9916     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9918     doc.ClearSelection2 True
9919     AddConfigurationState "second", Array("ring"), "second"
9920     Set feature = lastFeature
9921     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
9927     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9930     doc.ClearSelection2 True
9931     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9932     Set feature = InsertComponent("P01a", "block", transform, True)
9933     Remember "0", feature
9934     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9937     doc.ClearSelection2 True
9938     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9939     Set feature = InsertComponent("P02a", "ring", transform, False)
9940     Remember "1", feature
9941     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9944     doc.ClearSelection2 True
9945     AddDisplayStateState "View1", Array("ring"), "Default"
9946     Set feature = lastFeature
9947     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9953     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9954     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9956     doc.ClearSelection2 True
9957     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9958     Set feature = InsertComponent("P01a", "block", transform, True)
9959     Remember "0", feature
9960     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9963     doc.ClearSelection2 True
9964     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9965     Set feature = InsertComponent("P02a", "ring", transform, False)
9966     Remember "1", feature
9967     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9970     doc.ClearSelection2 True
9971     AddDisplayStateState "View1", Array("ring"), "View1"
9972     Set feature = lastFeature
9973     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9980     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9983     doc.ClearSelection2 True
9984     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9985     Set feature = InsertComponent("P01a", "block", transform, True)
9986     Remember "0", feature
9987     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9990     doc.ClearSelection2 True
9991     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9992     Set feature = InsertComponent("P02a", "ring", transform, False)
9993     Remember "1", feature
9994     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9997     doc.ClearSelection2 True
9998     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10000     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10002     doc.GraphicsRedraw2
10003     Set feature = lastFeature
10004     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10011     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10014     doc.ClearSelection2 True
10015     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10016     Set feature = InsertComponent("P01a", "block", transform, True)
10017     Remember "0", feature
10018     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10019     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10021     doc.ClearSelection2 True
10022     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10023     Set feature = InsertComponent("P02a", "ring", transform, False)
10024     Remember "1", feature
10025     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10028     doc.ClearSelection2 True
10029     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10031     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10033     doc.GraphicsRedraw2
10034     Set feature = lastFeature
10035     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10042     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10045     doc.ClearSelection2 True
10046     StartSketch "XZ", Nothing, 0.0#
10047     p = LocalPoint(0.0#, 0.0#, 0.0#)
10048     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10049     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10051     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10052     EndEntity
10053     Require segment, "Sketch entity creation failed"
10054     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10056     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10058     doc.SketchManager.InsertSketch True
10059     Set feature = NewestFeature()
10060     Remember "axis_circle", feature
10061     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10064     doc.ClearSelection2 True
10065     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10066     Remember "curve", feature
10067     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10070     doc.ClearSelection2 True
10071     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10072     Remember "profile_plane", feature
10073     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10076     doc.ClearSelection2 True
10077     StartSketchOnFeature Ref("profile_plane")
10078     VerifyProfilePlane
10079     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10080     ProfileCentre p
10081     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10082     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10084     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10085     EndEntity
10086     Require segment, "Sketch entity creation failed"
10087     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10088     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10090     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10092     doc.SketchManager.InsertSketch True
10093     Set feature = NewestFeature()
10094     Remember "profile", feature
10095     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10098     doc.ClearSelection2 True
10099     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10101     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10102     Set feature = Ref("curve")
10103     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10105     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10106     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10113     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10116     doc.ClearSelection2 True
10117     StartSketch "XZ", Nothing, 0.0#
10118     p = LocalPoint(0.0#, 0.0#, 0.0#)
10119     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10120     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10122     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10123     EndEntity
10124     Require segment, "Sketch entity creation failed"
10125     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10127     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10129     doc.SketchManager.InsertSketch True
10130     Set feature = NewestFeature()
10131     Remember "axis_circle", feature
10132     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10133     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10135     doc.ClearSelection2 True
10136     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10137     Remember "curve", feature
10138     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10139     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10141     doc.ClearSelection2 True
10142     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10143     Remember "profile_plane", feature
10144     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10147     doc.ClearSelection2 True
10148     StartSketchOnFeature Ref("profile_plane")
10149     VerifyProfilePlane
10150     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10151     ProfileCentre p
10152     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10153     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10155     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10156     EndEntity
10157     Require segment, "Sketch entity creation failed"
10158     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10159     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10161     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10163     doc.SketchManager.InsertSketch True
10164     Set feature = NewestFeature()
10165     Remember "profile", feature
10166     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10167     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10169     doc.ClearSelection2 True
10170     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10172     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10173     Set feature = Ref("curve")
10174     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10176     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10177     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10184     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10187     doc.ClearSelection2 True
10188     StartSketch "XZ", Nothing, 0.0#
10189     p = LocalPoint(0.0#, 0.0#, 0.0#)
10190     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10191     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10193     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10194     EndEntity
10195     Require segment, "Sketch entity creation failed"
10196     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10198     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10200     doc.SketchManager.InsertSketch True
10201     Set feature = NewestFeature()
10202     Remember "axis_circle", feature
10203     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10204     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10206     doc.ClearSelection2 True
10207     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10208     Remember "curve", feature
10209     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10210     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10212     doc.ClearSelection2 True
10213     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10214     Remember "profile_plane", feature
10215     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10218     doc.ClearSelection2 True
10219     StartSketchOnFeature Ref("profile_plane")
10220     VerifyProfilePlane
10221     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10222     ProfileCentre p
10223     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10224     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10226     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10227     EndEntity
10228     Require segment, "Sketch entity creation failed"
10229     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10230     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10232     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10234     doc.SketchManager.InsertSketch True
10235     Set feature = NewestFeature()
10236     Remember "profile", feature
10237     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10240     doc.ClearSelection2 True
10241     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10243     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10244     Set feature = Ref("curve")
10245     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10247     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10248     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10255     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10258     doc.ClearSelection2 True
10259     StartSketch "XZ", Nothing, 0.0#
10260     p = LocalPoint(0.0#, 0.0#, 0.0#)
10261     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10262     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10264     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10265     EndEntity
10266     Require segment, "Sketch entity creation failed"
10267     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10269     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10271     doc.SketchManager.InsertSketch True
10272     Set feature = NewestFeature()
10273     Remember "axis_circle", feature
10274     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10277     doc.ClearSelection2 True
10278     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10279     Remember "curve", feature
10280     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10281     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10283     doc.ClearSelection2 True
10284     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10285     Remember "profile_plane", feature
10286     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10289     doc.ClearSelection2 True
10290     StartSketchOnFeature Ref("profile_plane")
10291     VerifyProfilePlane
10292     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10293     ProfileCentre p
10294     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10295     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10297     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10298     EndEntity
10299     Require segment, "Sketch entity creation failed"
10300     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10301     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10303     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10305     doc.SketchManager.InsertSketch True
10306     Set feature = NewestFeature()
10307     Remember "profile", feature
10308     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10311     doc.ClearSelection2 True
10312     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10314     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10315     Set feature = Ref("curve")
10316     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10318     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10319     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10326     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10329     doc.ClearSelection2 True
10330     StartSketch "XZ", Nothing, 0.0#
10331     p = LocalPoint(0.0#, 0.0#, 0.0#)
10332     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10333     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10335     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10336     EndEntity
10337     Require segment, "Sketch entity creation failed"
10338     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10340     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10342     doc.SketchManager.InsertSketch True
10343     Set feature = NewestFeature()
10344     Remember "axis_circle", feature
10345     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10346     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10348     doc.ClearSelection2 True
10349     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10350     Remember "curve", feature
10351     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10354     doc.ClearSelection2 True
10355     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10356     Remember "profile_plane", feature
10357     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10360     doc.ClearSelection2 True
10361     StartSketchOnFeature Ref("profile_plane")
10362     VerifyProfilePlane
10363     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10364     ProfileCentre p
10365     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10366     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10368     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10369     EndEntity
10370     Require segment, "Sketch entity creation failed"
10371     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10372     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10374     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10376     doc.SketchManager.InsertSketch True
10377     Set feature = NewestFeature()
10378     Remember "profile", feature
10379     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10382     doc.ClearSelection2 True
10383     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10385     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10386     Set feature = Ref("curve")
10387     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10389     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10390     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10397     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10400     doc.ClearSelection2 True
10401     StartSketch "XZ", Nothing, 0.0#
10402     p = LocalPoint(0.0#, 0.0#, 0.0#)
10403     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10404     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10406     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10407     EndEntity
10408     Require segment, "Sketch entity creation failed"
10409     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10411     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10413     doc.SketchManager.InsertSketch True
10414     Set feature = NewestFeature()
10415     Remember "axis_circle", feature
10416     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10417     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10419     doc.ClearSelection2 True
10420     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10421     Remember "curve", feature
10422     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10425     doc.ClearSelection2 True
10426     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10427     Remember "profile_plane", feature
10428     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10431     doc.ClearSelection2 True
10432     StartSketchOnFeature Ref("profile_plane")
10433     VerifyProfilePlane
10434     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10435     ProfileCentre p
10436     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10437     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10439     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10440     EndEntity
10441     Require segment, "Sketch entity creation failed"
10442     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10443     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10445     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10447     doc.SketchManager.InsertSketch True
10448     Set feature = NewestFeature()
10449     Remember "profile", feature
10450     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10453     doc.ClearSelection2 True
10454     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10456     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10457     Set feature = Ref("curve")
10458     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10460     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10461     Remember "4", feature
End Sub

Private Sub Build103()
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
10487     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10490     doc.ClearSelection2 True
10491     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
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
    stepLabel = currentIdentity & ": ClearSelection2"
10516     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10518     doc.SketchManager.InsertSketch True
10519     Set feature = NewestFeature()
10520     Remember "profile", feature
10521     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10524     doc.ClearSelection2 True
10525     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10527     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10528     Set feature = Ref("curve")
10529     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10531     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10532     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10539     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10542     doc.ClearSelection2 True
10543     StartSketch "XZ", Nothing, 0.0#
10544     p = LocalPoint(0.0#, 0.0#, 0.0#)
10545     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10546     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10548     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10549     EndEntity
10550     Require segment, "Sketch entity creation failed"
10551     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10553     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10555     doc.SketchManager.InsertSketch True
10556     Set feature = NewestFeature()
10557     Remember "axis_circle", feature
10558     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10561     doc.ClearSelection2 True
10562     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10563     Remember "curve", feature
10564     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10565     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10567     doc.ClearSelection2 True
10568     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10569     Remember "profile_plane", feature
10570     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10573     doc.ClearSelection2 True
10574     StartSketchOnFeature Ref("profile_plane")
10575     VerifyProfilePlane
10576     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10577     ProfileCentre p
10578     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10579     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10581     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10582     EndEntity
10583     Require segment, "Sketch entity creation failed"
10584     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10585     PierceCircle segment, Ref("curve")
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
10596     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10598     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10599     Set feature = Ref("curve")
10600     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10602     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10603     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10612     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10615     doc.ClearSelection2 True
10616     StartSketch "XZ", Nothing, 0.0#
10617     p = LocalPoint(0.0#, 0.0#, 0.0#)
10618     q = LocalPoint(0.04#, 0.0#, 0.0#)
10619     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10620     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10622     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10623     EndEntity
10624     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10626     segment.ConstructionGeometry = False
10627     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10628     p = LocalPoint(0.04#, 0.0#, 0.0#)
10629     q = LocalPoint(0.04#, 0.0#, 0.005#)
10630     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10631     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10633     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10634     EndEntity
10635     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10637     segment.ConstructionGeometry = False
10638     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10639     p = LocalPoint(0.04#, 0.0#, 0.005#)
10640     q = LocalPoint(0.005#, 0.0#, 0.005#)
10641     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10642     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10644     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10645     EndEntity
10646     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10648     segment.ConstructionGeometry = False
10649     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10650     p = LocalPoint(0.005#, 0.0#, 0.005#)
10651     q = LocalPoint(0.005#, 0.0#, 0.03#)
10652     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10653     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10655     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10656     EndEntity
10657     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10659     segment.ConstructionGeometry = False
10660     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10661     p = LocalPoint(0.005#, 0.0#, 0.03#)
10662     q = LocalPoint(0.0#, 0.0#, 0.03#)
10663     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10664     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10666     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10667     EndEntity
10668     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10670     segment.ConstructionGeometry = False
10671     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10672     p = LocalPoint(0.0#, 0.0#, 0.03#)
10673     q = LocalPoint(0.0#, 0.0#, 0.0#)
10674     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10675     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10677     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10678     EndEntity
10679     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10681     segment.ConstructionGeometry = False
10682     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10684     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10686     doc.SketchManager.InsertSketch True
10687     Set feature = NewestFeature()
10688     Remember "0", feature
10689     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10692     doc.ClearSelection2 True
10693     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10695     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10697     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10698     Remember "1", feature
10699     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10702     doc.ClearSelection2 True
10703     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10704     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10706     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10707     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10712     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10713     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10715     doc.ClearSelection2 True
10716     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10717     Set feature = doc
10718     Remember "0", feature
End Sub
