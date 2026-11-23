Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.23.1 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.23.1"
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
149     On Error GoTo Fatal
150     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
152     Set app = Application.SldWorks
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
154     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
155         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
156             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
158             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
162     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
163     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
165     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
167     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
168     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
170     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
172     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
173     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
175     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
177     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
178     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
180     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
182     revision = app.RevisionNumber()
183     pieces = Split(revision, ".")
184     swMajor = CLng(pieces(0))
185     version = CStr(CLng(pieces(0)) + 1992)
186     build = "0"
187     If UBound(pieces) > 0 Then
188         build = pieces(1)
189         For i = 2 To UBound(pieces)
190             build = build & "-" & pieces(i)
        Next i
    End If
193     target = OUTPUT_FOLDER
194     Set fs = CreateObject("Scripting.FileSystemObject")
195     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
198         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
200         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
203     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
205     folder = fs.BuildPath(target, root)
206     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
208     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
209         attempt = attempt + 1
210         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
212         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
215     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
217     oldStep = app.GetUserPreferenceIntegerValue(78)
218     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
220     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
221     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
223     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
224     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
225     Set skipBuilt = CreateObject("Scripting.Dictionary")
226     runBuild = build
227     runVersion = version
228     ScanCrashes target, root, folder, version, build
229     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
230         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
232         FindBuilt target, root, version, build
233         ResolveSkips folder
    End If
235     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
237         If skipBuilt.Exists(DesignId(i)) Then
238             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
240             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
243     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
245     Set shellApp = CreateObject("WScript.Shell")
246     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
250     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
251     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
252     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
253     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
256     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
257     On Error Resume Next
258     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
259     Resume Cleanup
Cleanup:
261     On Error Resume Next
262     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
264     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
265     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
266     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
268     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
269     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
270     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
272     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
273     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
274     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
276     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
277     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
278     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
280     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
281     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
282     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
291     On Error GoTo Failed
292     Set doc = Nothing
293     Set loadedDocs = Nothing
294     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
295     attemptErrorsSaved = False
296     started = Timer
297     identity = DesignId(index)
298     currentIdentity = identity
299     Set mitigations = CreateObject("Scripting.Dictionary")
300     Set primaryFailures = CreateObject("Scripting.Dictionary")
301     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
302     matrixLogged = False
303     drivenCount = 0
304     Set widthDimension = Nothing
305     apiInputs = "": callInputs = ""
306     stepLabel = identity & ": preflight"
307     status = "failed"
308     files = "[]"
309     currentFolder = folder
310     message = Unsupported(index)
311     If Len(message) = 0 Then message = MissingDependency(index, folder)
312     If Len(message) = 0 Then message = VersionGate(index, major)
313     If major < 26 Then message = "needs SolidWorks 2018+"
314     If Len(message) > 0 Then
315         status = "not_scripted"
316         GoTo Finished
    End If
    stepLabel = currentIdentity & ": Exists"
319     If CandidateCount(index) = 0 And crashedUnits.Exists(identity & "|-") Then
320         message = "crashed SolidWorks in " & CStr(crashedUnits(identity & "|-")) & "; skipped"
321         AppendLog folder, identity, "crash guard", 0, 0, "skipped " & identity & ": " & message
322         status = "failed"
    ElseIf CandidateCount(index) = 0 Then
324         AttemptDesign index, folder, True
325         ClearMarker folder
326         status = "ok"
327         files = attemptFiles
    Else
329         RunProbes index, folder, started, status, message, files
    End If
331     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
334     ClearMarker folder
335     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
336     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
337     status = "failed"
338     files = "[]"
339     Resume Finished
Finished:
341     On Error GoTo ReportFailed
342     priorRows = resultRows
343     If Len(priorRows) > 0 Then priorRows = priorRows & ","
344     GoSub PersistRow
345     On Error GoTo CleanupFailed
346     EndEntity
347     If status <> "ok" Then
348         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
350         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
352         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
354         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
356         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
358         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
360     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
362         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
364         app.CloseDoc doc.GetTitle()
    End If
366     Set doc = Nothing
367     If Not loadedDocs Is Nothing Then
368         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
370             app.CloseDoc CStr(title)
        Next title
    End If
373     Set loadedDocs = Nothing
374     On Error GoTo ReportFailed
375     GoSub PersistRow
376     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
377     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
380     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
381     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
382     status = "failed"
383     files = "[]"
384     GoSub PersistRow
385     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
388     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
390     elapsed = Timer - started
391     If elapsed < 0 Then elapsed = elapsed + 86400#
392     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
396     If CandidateCount(index) > 0 And status <> "not_scripted" Then
397         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
399     resultRow = resultRow & "}"
400     resultRows = priorRows & resultRow
401     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
402     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
407     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
409     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
411     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
413     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
415     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
417     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
419     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
425     i = 1
426     Do While i <= Len(row)
427         c = Mid$(row, i, 1)
428         If c = "{" Then
429             depth = depth + 1
        ElseIf c = "}" Then
431             depth = depth - 1
        ElseIf c = Chr$(34) Then
433             token = ""
434             i = i + 1
435             Do While i <= Len(row)
436                 c = Mid$(row, i, 1)
437                 If c = "\" Then
438                     i = i + 1
439                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
441                     Exit Do
                Else
443                     token = token & c
                End If
445                 i = i + 1
            Loop
447             j = i + 1
448             Do While j <= Len(row) And Mid$(row, j, 1) = " "
449                 j = j + 1
            Loop
451             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
452             If isKey And token = key Then
453                 j = j + 1
454                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
455                     j = j + 1
                Loop
457                 If Mid$(row, j, 1) = Chr$(34) Then
458                     j = j + 1
459                     Do While j <= Len(row)
460                         c = Mid$(row, j, 1)
461                         If c = "\" Then
462                             j = j + 1
463                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
465                             Exit Do
                        Else
467                             JsonRowValue = JsonRowValue & c
                        End If
469                         j = j + 1
                    Loop
                End If
472                 Exit Function
            End If
        End If
475         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
483     Set fs = CreateObject("Scripting.FileSystemObject")
484     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
486     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
488         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
490             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
491                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
493                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
494                 depth = 0: inString = False
495                 For i = 1 To Len(text)
496                     c = Mid$(text, i, 1)
497                     If inString Then
498                         If c = "\" Then
499                             i = i + 1
                        ElseIf c = Chr$(34) Then
501                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
504                         inString = True
                    ElseIf c = "{" Then
506                         depth = depth + 1
507                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
509                         depth = depth - 1
510                         If depth = 0 Then
511                             row = Mid$(text, start, i - start + 1)
512                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
514                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
521     On Error GoTo 0
End Sub

Private Sub BeginUnit(ByVal folder As String, ByVal identity As String, ByVal candidate As String)
    ' Crash guard: the marker (recipe, candidate or "-", step label, SolidWorks version, build) is written and closed before the risky
    ' work, then the log line; ClearMarker removes it when the attempt ends, trapped failure or not. A crash leaves it behind.
    Dim channel As Integer, shown As String
528     shown = IIf(Len(candidate) > 0, candidate, "-")
529     channel = FreeFile
530     Open folder & "\inprogress.txt" For Output As #channel
531     Print #channel, identity & vbTab & shown & vbTab & "attempt" & vbTab & runVersion & vbTab & runBuild
532     Close #channel
533     AppendLog folder, identity, "start", 0, 0, "start " & identity & " candidate " & shown
End Sub

Private Sub ClearMarker(ByVal folder As String)
    Dim fs As Object
538     On Error Resume Next
539     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
541     If fs.FileExists(folder & "\inprogress.txt") Then fs.DeleteFile folder & "\inprogress.txt", True
542     Err.Clear
End Sub

Private Sub ScanCrashes(ByVal parent As String, ByVal ownName As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    ' Crash guard: an inprogress.txt left in a sibling output folder means that attempt crashed SolidWorks. It is renamed to crashed.txt
    ' (counted once) and, with the crashed.txt files of older runs, its recipe|candidate is skipped in this run, unless it was recorded on
    ' another SolidWorks version or build.
    Dim fs As Object, sub1 As Object, markerPath As String, knownPath As String, channel As Integer, textLine As String, fresh As Boolean
    Dim fields As Variant, sameBuild As Boolean, unitText As String, found As Boolean, lead As String
551     Set crashedUnits = CreateObject("Scripting.Dictionary")
552     Set fs = CreateObject("Scripting.FileSystemObject")
553     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
555     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
557         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": BuildPath"
559             markerPath = fs.BuildPath(sub1.Path, "inprogress.txt")
    stepLabel = currentIdentity & ": BuildPath"
561             knownPath = fs.BuildPath(sub1.Path, "crashed.txt")
562             found = False
    stepLabel = currentIdentity & ": FileExists"
564             If fs.FileExists(markerPath) Then
    stepLabel = currentIdentity & ": FileExists"
566                 If fs.FileExists(knownPath) Then fs.DeleteFile knownPath, True
    stepLabel = currentIdentity & ": MoveFile"
568                 fs.MoveFile markerPath, knownPath
569                 fresh = True: found = True
            ElseIf fs.FileExists(knownPath) Then
571                 fresh = False: found = True
            End If
573             If found Then
574                 lead = IIf(fresh, "previous run crashed during ", "known crash (crashed.txt): ")
575                 channel = FreeFile
576                 Open knownPath For Input As #channel
577                 Do While Not EOF(channel)
578                     Line Input #channel, textLine
579                     fields = Split(textLine, vbTab)
580                     If UBound(fields) >= 1 Then
581                         sameBuild = True
582                         If UBound(fields) >= 3 Then
583                             If Len(fields(3)) > 0 And fields(3) <> version Then sameBuild = False
                        End If
585                         If UBound(fields) >= 4 Then
586                             If Len(fields(4)) > 0 And fields(4) <> build Then sameBuild = False
                        End If
    stepLabel = currentIdentity & ": Name"
589                         unitText = fields(0) & " " & fields(1) & " (in " & sub1.Name & ")"
590                         If sameBuild Then
    stepLabel = currentIdentity & ": Exists"
592                             If Not crashedUnits.Exists(fields(0) & "|" & fields(1)) Then crashedUnits.Add fields(0) & "|" & fields(1), sub1.Name
593                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText
                        Else
595                             AppendLog folder, "setup", "crash guard", 0, 0, lead & unitText & "; recorded on another SolidWorks version or build, not skipped"
                        End If
                    End If
                Loop
599                 Close #channel
            End If
        End If
    Next sub1
603     Err.Clear
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
609     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
611         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
613     If found = 0 Then
614         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
615         Exit Sub
    End If
617     Do
618         changed = False
619         For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
621             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
622                 parts = Split(DependencyIds(i), ",")
623                 For k = 0 To UBound(parts)
624                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
626                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
628                         skipBuilt.Remove dependency
629                         rebuilt = rebuilt & " " & dependency
630                         found = found - 1
631                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
637     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
638     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
642     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
647     currentIdentity = identity
648     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
650     If Len(resultRows) > 0 Then resultRows = resultRows & ","
651     resultRows = resultRows & row
652     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
653     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
658     needle = """status"":" & Quote(status) & ",""error"""
659     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
667     identity = currentIdentity
668     BeginUnit folder, identity, probeCandidate
669     matrixLogged = False
670     drivenCount = 0
671     Set widthDimension = Nothing
672     probeNote = ""
673     Set refs = CreateObject("Scripting.Dictionary")
674     Set components = CreateObject("Scripting.Dictionary")
675     Set stateChecks = New Collection
676     Set loadedDocs = New Collection
677     Set lastFeature = Nothing
678     If IsDrawing(index) Then
679         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
681         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
683         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
684         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
685         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
687         loadedDocs.Add model.GetTitle()
    Else
689         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
692     Set doc = app.NewDocument(template, 0, 0#, 0#)
693     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
695     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
697     attemptOldErrors = doc.ShowFeatureErrorDialog
698     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
700     doc.ShowFeatureErrorDialog = False
701     BuildDesign index
702     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
704         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
706     VerifyEquations
707     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
708     Set fs = CreateObject("Scripting.FileSystemObject")
709     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
710     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
711     attemptFiles = "[]"
712     If Not saveResult Then Exit Sub
713     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
715     SaveFile fs.BuildPath(folder, native)
716     If IsDrawing(index) Then
717         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
719         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
721         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
723         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
726     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
728         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
730         app.CloseDoc doc.GetTitle()
731         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
733         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
735     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
741     On Error GoTo Failed
742     helixStartKnown = False
743     helixEndKnown = False
744     AttemptDesign index, folder, saveResult
745     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
748     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
749     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
755     On Error GoTo Failed
756     If doc Is Nothing Then entityModeSaved = False
757     EndEntity
758     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
760         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
762         app.CloseDoc doc.GetTitle()
    End If
764     Set doc = Nothing
765     attemptErrorsSaved = False
766     If Not loadedDocs Is Nothing Then
767         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
769             app.CloseDoc CStr(title)
        Next title
    End If
772     Set loadedDocs = Nothing
773     Exit Sub
Failed:
775     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
776     Set doc = Nothing
777     Set loadedDocs = Nothing
778     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
783     Set fs = CreateObject("Scripting.FileSystemObject")
784     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
786         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
792     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
793     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
794     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
803     count = CandidateCount(index)
804     probesJson = ""
805     probeKept = ""
806     status = "failed"
807     For k = 1 To count
808         itemName = CandidateName(index, k)
809         elapsed = Timer - started
810         If elapsed < 0 Then elapsed = elapsed + 86400#
811         If kept And elapsed > PROBE_SECONDS Then
812             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
813             entry = ProbeEntry(itemName, False, failure, "")
814             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        ElseIf crashedUnits.Exists(currentIdentity & "|" & itemName) Then
816             failure = "crashed SolidWorks in " & CStr(crashedUnits(currentIdentity & "|" & itemName)) & " (skipped)"
817             entry = ProbeEntry(itemName, False, failure, "")
818             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
819             If Len(summary) > 0 Then summary = summary & " | "
820             summary = summary & itemName & ": " & failure
        Else
822             probeCandidate = itemName
823             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
825                 Set mitigations = CreateObject("Scripting.Dictionary")
826                 Set primaryFailures = CreateObject("Scripting.Dictionary")
827                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
829             failure = TryAttempt(index, folder, Not kept)
830             ReleaseAttempt folder
831             ClearMarker folder
832             probeCandidate = ""
833             If Len(failure) = 0 Then
834                 entry = ProbeEntry(itemName, True, "", probeNote)
835                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
836                 If Not kept Then
837                     kept = True
838                     probeKept = Left$(itemName, 60)
839                     files = attemptFiles
840                     Set keptMitigations = mitigations
841                     Set keptPrimary = primaryFailures
842                     Set keptFallback = fallbackSuccesses
                End If
            Else
845                 entry = ProbeEntry(itemName, False, failure, "")
846                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
847                 If Len(summary) > 0 Then summary = summary & " | "
848                 summary = summary & itemName & ": " & failure
849                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
852         If k <= 20 Then
853             If Len(probesJson) > 0 Then probesJson = probesJson & ","
854             probesJson = probesJson & entry
        End If
    Next k
857     If kept Then
858         status = "ok"
859         Set mitigations = keptMitigations
860         Set primaryFailures = keptPrimary
861         Set fallbackSuccesses = keptFallback
    Else
863         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
870     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
871     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
876     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
878     TryTopologySelect = topology.Select4(appendSelection, data)
879     Exit Function
Failed:
881     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
886     If swMajor < 34 And Not always Then Exit Sub
887     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
888     mitigations(itemName) = mitigations(itemName) + 1
889     If primaryFailed Then
890         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
891         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
892         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
898     For Each itemName In mitigations.Keys
899         If Len(entries) > 0 Then entries = entries & " "
900         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
901         If primaryFailures.Exists(itemName) Then
902             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
905     If Len(entries) = 0 Then entries = "none"
906     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
911     For Each itemName In mitigations.Keys
912         If Len(entries) > 0 Then entries = entries & ","
913         counts = "{""count"":" & CStr(mitigations(itemName))
914         If primaryFailures.Exists(itemName) Then
915             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
917         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
919     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
924     channel = FreeFile
925     Open folder & "\FixtureBuilder.log" For Append As #channel
926     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
929     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
934     Set fs = CreateObject("Scripting.FileSystemObject")
935     If Len(tried) > 0 Then tried = tried & "; "
936     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
938     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
945     Set fs = CreateObject("Scripting.FileSystemObject")
946     Select Case kind
        Case "part"
948             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
950             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
952             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
954     If Len(override) > 0 Then
955         candidate = TryTemplate(override, tried)
956         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
959     defaultTemplate = app.GetUserPreferenceStringValue(preference)
960     If Len(defaultTemplate) > 0 Then
961         candidate = TryTemplate(defaultTemplate, tried)
962         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
965     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
967     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
969     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
971     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
973     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
975     extension = fs.GetExtensionName(filename)
976     For Each folder In Split(folders, ";")
977         folder = Trim$(CStr(folder))
978         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
980             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
981             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
983             match = fs.BuildPath(folder, "*." & extension)
984             If Len(tried) > 0 Then tried = tried & "; "
985             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
987             If fs.FolderExists(folder) Then
988                 match = Dir$(match)
989                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
991                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
992                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
993                     match = Dir$()
                Loop
            End If
        End If
    Next folder
998     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1002     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
1008     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1009     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
1015     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1017     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
1019     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
1021     Set manager = doc.Extension.CustomPropertyManager("")
1022     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1024         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1026         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
1029     configs = doc.GetConfigurationNames()
1030     If Not IsEmpty(configs) Then
1031         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
1033             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1034             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
1036                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
1038                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1046     text = Replace(text, "\", "\\")
1047     text = Replace(text, Chr$(34), "\" & Chr$(34))
1048     text = Replace(text, vbCr, "\r")
1049     text = Replace(text, vbLf, "\n")
1050     text = Replace(text, vbTab, "\t")
1051     For code = 0 To 31
1052         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1054     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1059     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
1060     Set regex = CreateObject("VBScript.RegExp")
1061     regex.Global = True
1062     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
1063     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1068     Set stream = CreateObject("ADODB.Stream")
1069     stream.Type = 2
1070     stream.Charset = "utf-8"
1071     stream.Open
1072     stream.WriteText text
1073     stream.Position = 0
1074     stream.Type = 1
1075     stream.Position = 3
1076     Set binaryStream = CreateObject("ADODB.Stream")
1077     binaryStream.Type = 1
1078     binaryStream.Open
1079     stream.CopyTo binaryStream
1080     binaryStream.SaveToFile path, 2
1081     binaryStream.Close
1082     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
1086     If itemName = "last" Then
1087         Set Ref = lastFeature
    Else
1089         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
1094     Require feature, "Feature API returned no feature"
1095     Set lastFeature = feature
1096     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
1098     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
1102     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
1106     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1112     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1114     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1116     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1119     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1121     If TypeOf entity Is SldWorks.SketchSegment Then
1122         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1124         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1126         Set topology = entity
1127         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1131             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1132             selected = TryTopologySelect(topology, appendSelection, data)
1133             afterSelect = before
1134             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1136                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1137                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1138                 If Select4Grew(appendSelection, before, afterSelect) Then
1139                     RecordMitigation "select4-false-but-selected", True
1140                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1141                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1146             selected = topology.Select4(appendSelection, data)
        End If
1148         If Not selected Then
1149             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
1150             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1152             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1153                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1155             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1163     If appendSelection Then
1164         Select4Grew = (after = before + 1)
    Else
1166         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1175     If Not appendSelection Then Exit Function
1176     RecordMitigation "multiselect2-append-count", True
1177     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1178     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1179     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1180     If after <> before + 1 Then Exit Function
1181     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1182     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1188     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1189     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1190     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1191     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1198     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1200     bodies = PartDocument(doc).GetBodies2(0, False)
1201     If Not IsEmpty(bodies) Then
1202         For Each body In bodies
1203             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1205                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1208                 entities = body.GetEdges()
            End If
1210             If Not IsEmpty(entities) Then
1211                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1213                     closeFlag = entity.GetClosestPointOn(x, y, z)
1214                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1215                     matches = False
1216                     If distance <= 0.0000001 ^ 2 Then
1217                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1219                             normal = entity.Normal
1220                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1223                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1225                             tangent = curve.Evaluate2(closeFlag(3), 1)
1226                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1227                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1230                     If matches Then
1231                         count = count + 1
1232                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1238     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1244     doc.ClearSelection2 True
1245     If Not face Is Nothing Then
1246         sketchPlane = "face"
1247         Pick face, False, 0
    Else
1249         sketchPlane = plane
1250         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1252         Set feature = doc.FirstFeature()
1253         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1255             If feature.GetTypeName2() = "RefPlane" Then
1256                 If count = wanted Then Exit Do
1257                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1260             Set feature = feature.GetNextFeature()
        Loop
1262         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1264         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1265         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1267             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1268             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1270             doc.ClearSelection2 True
1271             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1273             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1277     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1279     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1284     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1286     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1287     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1288     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1290     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1292     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1293     Require active, "Assembly activation failed"
1294     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1296     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1297     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1299     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1300     Set components(itemName) = component
1301     Ground component, grounded
1302     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1307     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1309     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1310     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1312         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1315         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1321     Set assemblyDoc = doc
1322     On Error GoTo Failed
1323     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1325     Set doc = component.GetModelDoc2()
1326     Require doc, "Component model is not loaded"
1327     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1328     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1330     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1331     Require ComponentGeom, "Component entity mapping failed"
1332     Exit Function
Failed:
1334     message = "(line " & CStr(Erl) & "): " & Err.Description
1335     Set doc = assemblyDoc
1336     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1344     If Left$(probeCandidate, 4) <> "face" Then
1345         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1346         Exit Function
    End If
1348     Set assemblyDoc = doc
1349     On Error GoTo Failed
1350     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1352     Set doc = component.GetModelDoc2()
1353     Require doc, "Component model is not loaded"
1354     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1355     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1357     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1359     faces = edge.GetTwoAdjacentFaces2()
1360     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1361     For i = LBound(faces) To UBound(faces)
1362         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1364         normal = face.Normal
1365         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1367         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1368             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1369             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1371                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1372                 Exit For
            End If
        End If
    Next i
1376     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1377     Exit Function
Failed:
1379     message = "(line " & CStr(Erl) & "): " & Err.Description
1380     Set doc = assemblyDoc
1381     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1386     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1390     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1396     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1397     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1401         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1403         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1404         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1405         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1406         upper = 0#
1407         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1409         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1410         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1413     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1414     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1424     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1426     bodies = PartDocument(doc).GetBodies2(0, False)
1427     If Not IsEmpty(bodies) Then
1428         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1430             entities = body.GetFaces()
1431             If Not IsEmpty(entities) Then
1432                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1434                     closeFlag = entity.GetClosestPointOn(x, y, z)
1435                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1437                         Set surface = entity.GetSurface()
1438                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1440                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1442                                 params = surface.CylinderParams
1443                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1444                                 If length > 0 Then
1445                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1446                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1447                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1448                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1449                                     If size > 0.000000001 Then
1450                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1451                                             count = count + 1
1452                                             Set CylinderFace = entity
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
1463     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1468     Set assemblyDoc = doc
1469     On Error GoTo Failed
1470     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1472     Set doc = component.GetModelDoc2()
1473     Require doc, "Component model is not loaded"
1474     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1475     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1477     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1478     Require ComponentCylinderGeom, "Component entity mapping failed"
1479     Exit Function
Failed:
1481     message = "(line " & CStr(Erl) & "): " & Err.Description
1482     Set doc = assemblyDoc
1483     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1492     box = component.GetBox(False, False)
1493     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1494     If nx <> 0 Then
1495         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1497         index = 1: sign = ny: plane = py
    Else
1499         index = 2: sign = nz: plane = pz
    End If
1501     a = sign * (box(index) - plane)
1502     b = sign * (box(index + 3) - plane)
1503     low = a: high = b
1504     If b < a Then
1505         low = b: high = a
    End If
1507     centre = (low + high) / 2
1508     If wantOutside Then
1509         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1511         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1513     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1520     Set surface = entity.GetSurface()
1521     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1523     params = surface.CylinderParams
1524     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1525     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1530     For Each item In values
1531         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1537     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1539     For Each key In components.Keys
1540         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1542         map(CStr(key)) = CStr(component.Name2)
    Next key
1544     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1555     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1556         RecordMitigation "showconfiguration-already-active", False, True
1557         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1560     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1562     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1563     If nowActive = configName Then
1564         If Not shown Then
1565             RecordMitigation "showconfiguration-false-but-active", True, True
1566             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1568         Exit Sub
    End If
1570     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1579     Set configManager = doc.ConfigurationManager
1580     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1582     existing = doc.GetConfigurationNames()
1583     If Not IsEmpty(existing) Then
1584         For Each item In existing
1585             If Len(names) > 0 Then names = names & ", "
1586             names = names & CStr(item)
1587             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1591     Set config = configManager.ActiveConfiguration
1592     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1594     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1597     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1598     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1600     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1602     If config.Name <> configName Then
1603         RecordMitigation "configuration-activate-after-add", True, True
1604         ActivateConfiguration doc, configName, "the new configuration"
1605         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1607     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1610         instance = CStr(components(CStr(item)).Name2)
1611         statuses = ""
1612         For attempt = 0 To 1
1613             If attempt = 1 Then
1614                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1616                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1619             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1621             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1622             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1623             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1625             status = component.SetSuppression2(0)
1626             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1627             If status = swSuppressionChangeOk Then
1628                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1629                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1630                 Exit For
            End If
        Next attempt
1633         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1635     wanted = master
1636     If requestedActive <> "master" Then wanted = configName
1637     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1639     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1641     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1642     Set entry = CreateObject("Scripting.Dictionary")
1643     entry("kind") = "configuration"
1644     entry("master") = master
1645     entry("name") = configName
1646     entry("active") = wanted
1647     entry("targets") = targets
1648     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1650     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1658     Set configManager = doc.ConfigurationManager
1659     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1661     Set config = configManager.ActiveConfiguration
1662     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1664     states = config.GetDisplayStates()
1665     If Not IsEmpty(states) Then
1666         For Each item In states
1667             If Len(names) > 0 Then names = names & ", "
1668             names = names & CStr(item)
1669             defaultState = CStr(item)
1670             count = count + 1
        Next item
    End If
1673     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1674     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1676     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1678     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1679     For Each item In targets
1680         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1682         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1684         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1686             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1688             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1690             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1691             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1694     wanted = defaultState
1695     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1697     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1698     Set entry = CreateObject("Scripting.Dictionary")
1699     entry("kind") = "display_state"
1700     entry("default") = defaultState
1701     entry("name") = stateName
1702     entry("active") = wanted
1703     entry("targets") = targets
1704     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1706     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1711     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1713     everyComponent = AssemblyDocument(model).GetComponents(True)
1714     If Not IsEmpty(everyComponent) Then
1715         For Each item In everyComponent
1716             Set component = item
    stepLabel = currentIdentity & ": Name2"
1718             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1721     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1729     existing = model.GetConfigurationNames()
1730     For Each item In existing
1731         If Len(names) > 0 Then names = names & ", "
1732         names = names & CStr(item)
1733         count = count + 1
1734         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1736     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1738     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1740     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1742     active = config.Name
1743     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1744     Set instanceMap = entry("components")
1745     For Each item In existing
1746         ActivateConfiguration model, CStr(item), "saved configuration"
1747         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1749         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1751             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1752             Set component = parts(CStr(instanceMap(label)))
1753             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1755             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1758     ActivateConfiguration model, active, "saved configuration (reactivating)"
1759     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1764     Set parts = SavedComponents(model)
1765     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1767     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1769         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1770         Set component = parts(CStr(instanceMap(label)))
1771         expected = swComponentVisible
1772         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1774         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1782     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1784     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1786     states = config.GetDisplayStates()
1787     For Each item In states
1788         If Len(names) > 0 Then names = names & ", "
1789         names = names & CStr(item)
1790         count = count + 1
1791         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1793     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1795     CheckVisibility model, entry, CStr(entry("active"))
1796     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1798         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1799         CheckVisibility model, entry, CStr(item)
    Next item
1801     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1808     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1809     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1810     Require model, "The saved assembly could not be reopened to read its states back"
1811     On Error GoTo Failed
1812     For Each entry In stateChecks
1813         If Len(report) > 0 Then report = report & "; "
1814         If CStr(entry("kind")) = "configuration" Then
1815             report = report & ReadBackConfiguration(model, entry)
        Else
1817             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1821     app.CloseDoc model.GetTitle()
1822     CheckSavedStates = "saved file read back: " & report
1823     Exit Function
Failed:
1825     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1827     app.CloseDoc model.GetTitle()
1828     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1833     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1835     Set feature = doc.FirstFeature()
1836     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1838         If feature.GetTypeName2() = "RefPlane" Then
1839             If count = wanted Then Exit Do
1840             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1843         Set feature = feature.GetNextFeature()
    Loop
1845     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1849     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1850     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1852         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1853         Require feature, "Reference plane failed"
1854         Set feature = NewestFeature()
    End If
1856     Require feature, "Reference plane failed"
1857     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1863     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1865     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1867     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1868     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1870     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1872     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1874     doc.ClearSelection2 True
1875     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1877     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1878     Set WorldAxis = NewestFeature()
1879     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1885     Set vertex = edge.GetStartVertex()
1886     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1888     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1890     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1891     For i = 0 To 1
1892         Set vertex = vertices(i)
1893         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1895         point = vertex.GetPoint()
1896         If PointDistance(point, startPoint) <= 0.0000001 Then
1897             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1899             radii(i) = endRadius
        Else
1901             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1904     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1905     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1909     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1915     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1916     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1918     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1923     ReDim result(LBound(values) To UBound(values))
1924     For i = LBound(values) To UBound(values)
1925         result(i) = CDbl(values(i))
    Next i
1927     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1932     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1934     Set point = app.GetMathUtility().CreatePoint(coordinates)
1935     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1937     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1939     Set point = point.MultiplyTransform(sketchTransform)
1940     Require point, "Math point transform failed"
1941     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1944         values = point.ArrayData
1945         RecordMitigation "arraydata-copy-always"
1946         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1947             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1949             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1953         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1964     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1965     matrix = TransformValues(sketchTransform)
1966     If Not MatrixUsable(matrix) Then Exit Function
1967     localValues = MatrixPoint(matrix, x, y, z)
1968     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1969     RecordMitigation "localpoint-arraydata-mismatch"
1970     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1973     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1982     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1983     If planar Then
1984         mapped = PlaneMap(x, y, z)
1985         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1986             RecoverLocalPoint = mapped
1987             Exit Function
        End If
    End If
1990     RecordMitigation "localpoint-zero-detected"
1991     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1992     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1993     If Not matrixLogged Then
1994         If IsArray(matrix) Then
1995             note = note & " matrix=" & NumberList(matrix)
        Else
1997             note = note & " matrix=unavailable"
        End If
1999         matrixLogged = True
    End If
2001     If MatrixUsable(matrix) Then
2002         localValues = MatrixPoint(matrix, x, y, z)
2003         If planar Then
2004             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
2005                 RecordMitigation "localpoint-matrix-mismatch"
2006                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
2007                 localValues = Empty
            End If
        End If
2010         If IsArray(localValues) Then
2011             RecordMitigation "localpoint-matrix"
2012             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
2013             RecoverLocalPoint = localValues
2014             Exit Function
        End If
    End If
2017     If planar Then
2018         RecordMitigation "localpoint-planemap"
2019         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
2020         RecoverLocalPoint = mapped
2021         Exit Function
    End If
2023     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
2024     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
2030     On Error GoTo Failed
2031     TransformValues = sketchTransform.ArrayData
2032     Exit Function
Failed:
2034     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
2040     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2050     If Not IsArray(matrix) Then Exit Function
2051     first = LBound(matrix)
2052     If UBound(matrix) - first < 12 Then Exit Function
2053     For i = 0 To 12
2054         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2056     For i = 0 To 2
2057         For j = 0 To 2
2058             dot = 0#
2059             For k = 0 To 2
2060                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2062             expected = 0#
2063             If i = j Then expected = 1#
2064             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2067     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2073     first = LBound(matrix)
2074     scaleFactor = CDbl(matrix(first + 12))
2075     For j = 0 To 2
2076         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2078     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2083     For i = LBound(values) To UBound(values)
2084         If i > LBound(values) Then text = text & ","
2085         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2087     NumberList = text
End Function

Private Sub BeginEntity()
2091     If swMajor < 34 Then Exit Sub
2092     oldAddToDB = doc.SketchManager.AddToDB
2093     entityModeSaved = True
2094     doc.SketchManager.AddToDB = True
2095     RecordMitigation "addtodb-always"
2096     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
2100     If Not entityModeSaved Then Exit Sub
2101     doc.SketchManager.AddToDB = oldAddToDB
2102     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2108     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2110     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2112     Set display = doc.AddDimension2(x, y, z)
2113     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2115     Set value = display.GetDimension2(0)
2116     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2118     value.SystemValue = size
2119     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2126     Set equations = doc.GetEquationMgr()
2127     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2129     index = equations.Add2(equations.GetCount(), text, True)
2130     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2136     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2138     text = """" & target.FullName & """ = " & rightSide
2139     AddEquation text
2140     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2141     Set drivenDimensions(drivenCount) = target
2142     drivenExpected(drivenCount) = expected
2143     drivenLabels(drivenCount) = label & ": " & text
2144     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2149     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2151         measured = drivenDimensions(i).SystemValue
2152         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2160     Set feature = doc.FeatureByPositionReverse(0)
2161     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2163         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2165     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2171     Set feature = doc.FirstFeature()
2172     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2174         If feature.GetTypeName2() = wanted Then
2175             Set FindFeature = feature
2176             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2179         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2185     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2186     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
2192     bodies = SolidBodies()
2193     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2195         properties = body.GetMassProperties(1#)
2196         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2198     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2204     bodies = SolidBodies()
2205     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2207         properties = body.GetMassProperties(1#)
2208         total = total + CDbl(properties(LBound(properties) + 3))
2209         For i = 0 To 2
2210             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2213     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2214     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2221     direction(axisIndex) = side
2222     bodies = SolidBodies()
2223     first = True
2224     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2226         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2227         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2232         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2233         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2239     measured = MeasuredVolume()
2240     tolerance = 0.0001 * Abs(expected)
2241     If tolerance < 0.05 Then tolerance = 0.05
2242     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2243     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2248     measured = MeasuredExtreme(axisIndex, side)
2249     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2250     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2251     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2256     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2257     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2258     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2263     Set feature = FindFeature("SheetMetal")
2264     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2266     Set sheetData = feature.GetDefinition()
2267     Require sheetData, "Sheet-Metal feature data unavailable"
2268     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2273             Set allowance = sheetData.GetCustomBendAllowance()
2274             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2276             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2278             measured = allowance.KFactor
    End Select
2280     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2281     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2285     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2286     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2292     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2294         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2295         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2297         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2299         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2302     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2304     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2305     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2315     baseRoute = ""
2316     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2317     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2318     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2320     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2321     If Not feature Is Nothing Then
2322         baseRoute = "insert"
2323         Set BaseFlangeFeature = feature
2324         Exit Function
    End If
2326     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2330     RecordMitigation "baseflange-doc-example", True, True
2331     PrepareBaseFlange profileFeature, kFactor, False
2332     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2334     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2335     If Not feature Is Nothing Then
2336         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2338         Set sheet = FindFeature("SheetMetal")
2339         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2341         Set sheetData = sheet.GetDefinition()
2342         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2344         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2346         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2348         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2350         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2352         sheetData.ReleaseSelectionAccess
2353         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2354         baseRoute = "insert"
2355         Set BaseFlangeFeature = feature
2356         Exit Function
    End If
2358     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2360     RecordMitigation "baseflange-featuredata", True, True
2361     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2362     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2364     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2365     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2367     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2369     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2372     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2374         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2376         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2379         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2382     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2384     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2386     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2388     Set feature = doc.FeatureManager.CreateFeature(baseData)
2389     If Not feature Is Nothing Then
2390         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2391         baseRoute = "featuredata"
2392         Set BaseFlangeFeature = feature
2393         Exit Function
    End If
2395     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2396     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2402     Set flange = FindFeature("SMBaseFlange")
2403     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2405     Set baseFlangeData = flange.GetDefinition()
2406     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2408     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2409     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2411         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2413         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2416         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2418         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2421     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2423     baseFlangeData.ReleaseSelectionAccess
2424     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2425     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2430     near = MeasuredExtreme(axisIndex, -side)
2431     far = MeasuredExtreme(axisIndex, side)
2432     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2433         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2435         BaseFlangeSide = "wrong"
    Else
2437         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2442     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2447     doc.EditUndo2 1
2448     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2457     Set profileFeature = lastFeature
2458     Require profileFeature, "Base flange profileFeature sketch missing"
2459     origin = planeOffset * 1000#
2460     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2462     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2463     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2464     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2465     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2467         RecordMitigation "baseflange-thicken-reverse", True, True
2468         BaseFlangeUndo
2469         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2470         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2471         If verdict = "ok" Then
2472             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2474             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2477             RecordMitigation "baseflange-reverse-direction", True, True
2478             BaseFlangeUndo
2479             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2480             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2481             If verdict = "ok" Then
2482                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2484                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2487                 RecordMitigation "baseflange-modify-reverse", True, True
2488                 BaseFlangeUndo
2489                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2490                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2491                 For Each member In Array("ReverseThickness", "ReverseDirection")
2492                     If verdict = "ok" Then Exit For
2493                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2494                     FlipBuiltBaseFlange CStr(member), tried
2495                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2496                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2497                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2498                         FlipBuiltBaseFlange CStr(member), tried
2499                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2502                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2503                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2507     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2508     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2517     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2519     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2520     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2522     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2524     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2526     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2528     Set profileSketch = doc.SketchManager.ActiveSketch
2529     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2531     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2532     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2533     If IsArray(spanStart) Then
2534         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2535         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2536         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2540         doc.ClearSelection2 True
2541         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2543         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2545         segments = profileSketch.GetSketchSegments()
2546         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2547         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2549         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2551         Set endPoint = profileLine.GetEndPoint2()
2552         Require startPoint, "Converted flange edge has no start point"
2553         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2555         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2557         pb = Array(endPoint.X, endPoint.Y, 0#)
2558         count = 4
    End If
2560     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2561     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2562     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2563     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2564     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2565     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2566     For i = 0 To count - 2
2567         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2568         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2570         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2571         EndEntity
2572         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2575     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2577     doc.SketchManager.InsertSketch True
2578     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2582     Set flangeEdges(0) = edge
2583     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2584     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2592     ReDim edges(count - 1)
2593     ReDim sketches(count - 1)
2594     For i = 0 To count - 1
2595         Set edges(i) = flangeEdges(i)
2596         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2599     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2600     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2601     edgeList = edges
2602     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2604     result = flangeData.AddEdges(edgeList, sketchList)
2605     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2607     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2609     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2611     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2613     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2615     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2617     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2619     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2621     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2623     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2625     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2626     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2628         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2630         flangeData.UseReliefRatio = (reliefMode = 1)
2631         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2633             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2636             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2638             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2642     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2643     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2645     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2646     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2648     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2649     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2650         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2652     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2658     If reliefType = swCornerCircularRelief Then
2659         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2661         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2663         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2665         kept = cornerItem.SlotLength
    Else
2667         Exit Sub
    End If
2669     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2676     lengthMode = probeCandidate
2677     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2678     MultiEdgeLength = height
2679     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2680     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2681     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2691     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2693     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2695     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2696     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2698     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2700     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2701     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2705         RecordMitigation "corner-relief-body-scope", True, True
2706         bodyList = SolidBodies()
2707         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2708         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2710         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2712         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2713         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2714         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2715         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2717         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2718         If reliefError = swCornerReliefError_InvalidBody Then
2719             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2721             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2722             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2724             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2726         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2728     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2729     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2730     For index = LBound(corners) To UBound(corners)
2731         Set cornerItem = corners(index)
2732         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2734             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2736             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2738             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2743     For index = LBound(corners) To UBound(corners)
2744         Set cornerItem = corners(index)
2745         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2748     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2749     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2750     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2760     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2762     b = edge.GetEndVertex().GetPoint()
2763     length = PointDistance(a, b)
2764     If kind = "width" Then
2765         If PointDistance(corner, b) < 0.000000001 Then
2766             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2768             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2770         startAt = firstValue: endAt = firstValue + secondValue
    Else
2772         k = 0
2773         For i = 1 To 2
2774             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2776         If b(k) < a(k) Then
2777             swap = a: a = b: b = swap
        End If
2779         startAt = firstValue: endAt = length - secondValue
    End If
2781     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2782     For i = 0 To 2
2783         unit(i) = (b(i) - a(i)) / length
2784         startPoint(i) = a(i) + unit(i) * startAt
2785         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2787     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2794     first = LBound(matrix)
2795     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2796     length = Sqr(du * du + dv * dv)
2797     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2798     nu = -dv / length: nv = du / length
2799     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2800     If component * side < 0 Then
2801         nu = -nu: nv = -nv: component = -component
    End If
2803     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2804     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2815     candidate = probeCandidate
2816     If Len(candidate) = 0 Then candidate = "reverse-false"
2817     reverseSide = (Right$(candidate, 12) = "reverse-true")
2818     before = MeasuredExtreme(hemAxis, 1)
2819     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2820     target(0) = x: target(1) = y: target(2) = z
2821     If Left$(candidate, 15) = "edge-other-face" Then
2822         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2825     doc.ClearSelection2 True
2826     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2827     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2829     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2830     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2832     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2833     after = MeasuredExtreme(hemAxis, 1)
2834     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2835     added = volumeAfter - volumeBefore
2836     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2837     If added < 0.001 Then
2838         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2839         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2841     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2842     middle = before - thickness * 1000# / 2#
2843     delta = centroid - middle
2844     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2845     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2846     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2847     probeNote = noteText
2848     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2853     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2854     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2855         RecordMitigation "hem-edge-at-flange-top", False, True
2856         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2861     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2871     matrix = view.ModelToViewTransform.ArrayData
2872     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2873     first = LBound(matrix)
2874     For i = 0 To 5
2875         ones = 0
2876         zeros = 0
2877         For j = 0 To 2
2878             If i < 3 Then
2879                 value = CDbl(matrix(first + 3 * i + j))
            Else
2881                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2883             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2884             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2886         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2888     For i = 0 To 2
2889         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2896     first = LBound(matrix)
2897     For j = 0 To 2
2898         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2900     For i = 0 To 2
2901         For j = 0 To 2
2902             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2905     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2909     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2917     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2922     For i = 0 To 2
2923         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2925     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2931     stored = record(key)
2932     If convert = 0 Then
2933         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2935         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2946     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2948     matrix = view.ModelToViewTransform.ArrayData
2949     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2951     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2952     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2953     Set found = New Collection
2954     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2956         Set curve = entity.GetCurve()
2957         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2959             If curve.IsLine() Then
2960                 Set record = CreateObject("Scripting.Dictionary")
2961                 record("kind") = "line"
2962                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2964                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2966                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2968                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2971                 parameters = curve.CircleParams
2972                 Set record = CreateObject("Scripting.Dictionary")
2973                 record("kind") = "circle"
2974                 Set record("entity") = entity
2975                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2977                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2982     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2983     chosen = -1
2984     For convert = 0 To 1
2985         ok = True
2986         For Each record In found
2987             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2988             If record("kind") = "line" Then
2989                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2992         If ok Then
2993             chosen = convert
2994             Exit For
        End If
    Next convert
2997     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2998     spaceName = IIf(chosen = 0, "model", "view")
2999     For Each record In found
3000         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3001         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
3003     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3009     For Each record In records
3010         If record("kind") = "line" Then
3011             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3012                 Set PlanSingle = record
3013                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3022     For Each record In records
3023         If record("kind") = "circle" Then
3024             If NearFlat(record("a"), point) Then
3025                 Set PlanReference = record
3026                 Exit Function
            End If
        End If
    Next record
3030     For Each record In records
3031         If record("kind") = "line" Then
3032             a = record("a")
3033             b = record("b")
3034             runX = b(0) - a(0)
3035             runY = b(1) - a(1)
3036             size = Sqr(runX * runX + runY * runY)
3037             If size > 0.000000001 Then
3038                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3039                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3040                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3041                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3042                         Set PlanReference = record
3043                         Exit Function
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
3055     dx = second(0) - first(0)
3056     dy = second(1) - first(1)
3057     length = Sqr(dx * dx + dy * dy)
3058     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3059     Set lineRecord = PlanSingle(records, first, second)
3060     If Not lineRecord Is Nothing Then
3061         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3063         DimensionPlan.Add lineRecord
3064         Exit Function
    End If
3066     Set one = PlanReference(records, first, dx / length, dy / length)
3067     Set two = PlanReference(records, second, dx / length, dy / length)
3068     If one Is Nothing Or two Is Nothing Then Exit Function
3069     If one Is two Then Exit Function
3070     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
3072     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
3074     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3078     On Error GoTo Failed
3079     Pick entity, appendSelection, 0
3080     TryPick = True
3081     Exit Function
Failed:
3083     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3090     doc.ClearSelection2 True
3091     If source Is Nothing Then
3092         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
3094         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
3097         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3099         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
3101         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3103     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3105     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3107     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3108         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3110         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3112         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3114         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3115         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3117     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3123     For Each record In plan
3124         If Len(kinds) > 0 Then kinds = kinds & "+"
3125         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3128     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3130     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3132     doc.ClearSelection2 True
3133     Set pickView = view
3134     i = 0
3135     For Each record In plan
3136         If Not TryPick(record("entity"), i > 0) Then
3137             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3139             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3140             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3142         i = i + 1
    Next record
3144     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3146     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3148     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3150     Set display = doc.AddDimension2(textX, textY, 0#)
3151     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3153     Set dimensionValue = display.GetDimension2(0)
3154     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3156     measured = dimensionValue.SystemValue / 0.001
3157     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3159     doc.ClearSelection2 True
3160     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3166     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3168     Set view = drawingInterface.GetFirstView()
3169     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3171         Set display = view.GetFirstDisplayDimension5()
3172         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3174             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3175             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3177             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3179             If seen.Exists(key) Then
3180                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3183                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3186             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3189         Set view = view.GetNextView()
    Loop
3191     For i = LBound(expected) To UBound(expected)
3192         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3194         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3195         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3197             seen.Remove key
        Else
3199             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3203     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3204     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3215     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3217     Set sheetObject = drawingInterface.GetCurrentSheet()
3218     Require sheetObject, "The new drawing has no current sheet"
3219     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3221     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3222     labels = Array("base", "vertical", "beside")
3223     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3224     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3225     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3226     For k = 0 To 2
3227         Set activeView = views(k)
3228         axes(k) = ViewDrop(activeView)
3229         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3231         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3233     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3234     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3235     ReDim expected(UBound(dims))
3236     For index = 0 To UBound(dims)
3237         dimensionItem = dims(index)
3238         expected(index) = CDbl(dimensionItem(0))
3239         chosenView = -1
3240         For k = 0 To 2
3241             If Not cacheDone(k) Then
3242                 Set activeView = views(k)
3243                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3244                 cacheDone(k) = True
            End If
3246             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3247             If Not plan Is Nothing Then
3248                 chosenView = k
3249                 Exit For
            End If
        Next k
3252         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3253         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3255         outline = activeView.GetOutline()
3256         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3257         text = ""
    stepLabel = currentIdentity & ": Count"
3259         For k = 0 To plan.Count - 1
3260             If k > 0 Then text = text & " + "
3261             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3264         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3266     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3273     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3275     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3276     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3278     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3279     If Err.Number = 0 Then SaveFile path
3280     failureNumber = Err.Number
3281     failure = Err.Description
3282     failingStep = stepLabel
3283     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3285     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3286     stepLabel = failingStep
3287     On Error GoTo 0
3288     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3289     stepLabel = currentIdentity & ": DXF file check"
3290     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3292     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3294     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3296     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3301     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3302     Set BreakCornerFeature = NewestFeature()
3303     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3305     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3311     Set FoldedFlatPattern = FindFeature("FlatPattern")
3312     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3314     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3315     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3316     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3328     along = distance: across = distance * Tan(angle)
3329     If wantFlipped Then
3330         wanted = across: other = along
    Else
3332         wanted = along: other = across
    End If
3334     flipBit = wantFlipped
3335     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3337         doc.ClearSelection2 True
3338         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3339         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3341         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3342         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3343         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3345         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3346         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3347         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3348         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3349         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3351         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3353         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3355         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3356         flipBit = Not flipBit
    Next attempt
3358     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3359     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3366     RecordMitigation "fillet3-variable-doc-example", True, True
3367     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3369     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3371         doc.ClearSelection2 True
3372         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3375     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3376     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3387     RecordMitigation "fillet-variable-featuredata", True, True
3388     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3389     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3390     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3392     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3394     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3395     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3397     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3398     Set edgeArray(0) = edge
3399     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3401     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3403     count = filletData.FilletItemsCount
3404     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3406         RecordMitigation "fillet-variable-access-selections", True, True
3407         firstCount = count
3408         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3409         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3411         accessed = filletData.AccessSelections(doc, Nothing)
3412         failureNumber = Err.Number
3413         failure = Err.Description
3414         Err.Clear
3415         On Error GoTo 0
3416         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3420             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3421             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3423         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3425         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3427         count = filletData.FilletItemsCount
3428         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3430             If accessed Then filletData.ReleaseSelectionAccess
3431             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3433         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3436     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3438     Set ends(1) = edge.GetEndVertex()
3439     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3441         Set filletItem = filletData.GetFilletItemAtIndex(index)
3442         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3443         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3445         point = filletItem.GetPoint()
3446         failure = Err.Description
3447         If Err.Number <> 0 Then point = Empty
3448         Err.Clear
3449         On Error GoTo 0
3450         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3451         matched = -1
3452         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3454             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3456         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3457         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3458         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3460         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3463     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3465     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3466     If VariableFilletFeatureData Is Nothing Then
3467         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3469         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 11 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin). Every route of the rounds 3-8 died at
    ' ISimpleFilletFeatureData2.AccessSelections on SolidWorks 2026; these avoid it, or call it on the feature's own data.
    Dim filletData As Object, feature As Object, edgeArray(0) As Object, edgeList As Variant
    Dim options As Long, count As Long, chosen As String
    Dim startRadius As Double, endRadius As Double
3479     chosen = probeCandidate
3480     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3481     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius))
3482     Set edgeArray(0) = edge
3483     edgeList = edgeArray
3484     If chosen = "fillet3-no-uniform-flag" Or chosen = "featurefillet-newer-api" Then
        ' Options Propagate|AttachEdges|KeepFeatures (193): UniformRadius (2, in the doc example route) is for constant radii.
3486         options = 1 Or 64 Or 128 Or straight
3487         Pick edge, False, 1
3488         callInputs = callInputs & " options=" & CStr(options) & " R1(m)=" & NumberList(Array(startRadius))
3489         If chosen = "fillet3-no-uniform-flag" Then
    stepLabel = currentIdentity & ": FeatureFillet3"
3491             Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
        Else
    stepLabel = currentIdentity & ": FeatureFillet"
3494             Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, radii, Empty, Empty)
        End If
3496         probeNote = chosen & ": options " & CStr(options) & ", Ftyp VariableRadius, " & IIf(feature Is Nothing, "no feature", "a feature")
3497         Set VariableFilletCandidate = feature
3498         Exit Function
    End If
3500     If chosen = "featuredata-no-access" Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3502         Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3503         If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3505         If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
    stepLabel = currentIdentity & ": IsMultipleRadius"
3507         filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": DefaultRadius"
3509         filletData.DefaultRadius = startRadius
    stepLabel = currentIdentity & ": Edges"
3511         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3513         count = filletData.FilletItemsCount
3514         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " after Edges, no AccessSelections"
3515         If count <> 2 Then Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge without AccessSelections; two end-vertex items expected (" & callInputs & ")"
3516         AssignFilletRadii filletData, edge, startRadius, endRadius
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3518         Set feature = doc.FeatureManager.CreateFeature(filletData)
3519         probeNote = "featuredata-no-access: " & callInputs
3520         Set VariableFilletCandidate = feature
3521         Exit Function
    End If
3523     Err.Raise 5, , "Unknown variable fillet candidate " & chosen
End Function

Private Sub AssignFilletRadii(ByVal filletData As Object, ByVal edge As Object, ByVal startRadius As Double, ByVal endRadius As Double)
    ' SetRadius on the two end-vertex fillet items; the item to vertex mapping is checked, never assumed.
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadii(1) As Double, matched As Long, k As Long, index As Long
    Dim assigned(1) As Boolean, failure As String
    stepLabel = currentIdentity & ": GetStartVertex"
3531     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3533     Set ends(1) = edge.GetEndVertex()
3534     endRadii(0) = startRadius: endRadii(1) = endRadius
    stepLabel = currentIdentity & ": FilletItemsCount"
3536     For index = 0 To filletData.FilletItemsCount - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3538         Set filletItem = filletData.GetFilletItemAtIndex(index)
3539         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3540         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3542         point = filletItem.GetPoint()
3543         failure = Err.Description
3544         If Err.Number <> 0 Then point = Empty
3545         Err.Clear
3546         On Error GoTo 0
3547         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3548         matched = -1
3549         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3551             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3553         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3554         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3555         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3557         filletData.SetRadius filletItem, endRadii(matched)
    Next index
3559     callInputs = callInputs & "; radii set start,end=" & NumberList(Array(startRadius, endRadius))
End Sub

Private Function YesNo(ByVal value As Boolean) As String
3563     If value Then
3564         YesNo = "True"
    Else
3566         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3575     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3577     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3579     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3580     If selected Or after = before + 1 Then
3581         If Not selected Then
3582             RecordMitigation "feature-select2-false-but-selected", True, True
3583             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3585         Exit Sub
    End If
3587     If Len(byNameType) > 0 Then
3588         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3590         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3592         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3593             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3594             Exit Sub
        End If
    End If
3597     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3603     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3604     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3606         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3608         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3610         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3611         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3612         If grew = 1 Then
3613             If i > 0 Then
3614                 RecordMitigation "start-point-select-type", True, True
3615                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3617             SelectStartPoint = CStr(kinds(i))
3618             Exit Function
        End If
    Next i
3621     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3627     If candidate Is Nothing Then
3628         Set made = NewestFeature()
    Else
3630         Set made = candidate
    End If
3632     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3634     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3636     shown = made.Name
3637     For Each piece In Split(LCase$(wanted), "|")
3638         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3640     If shown = beforeName Or Not found Then
3641         stepLabel = currentIdentity & ": " & apiName
3642         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3644     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3649     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3651     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3655     If returned Then Exit Sub
3656     RecordMitigation "variable-helix-call-returned-false", False, True
3657     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3665     Set helixData = helix.GetDefinition()
3666     If helixData Is Nothing Then
3667         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3668         Exit Sub
    End If
3670     pitchCount = "n/a"
3671     If wantVariable Then
3672         pitchCount = "unreadable"
3673         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3675         pitchCount = CStr(helixData.PitchCount)
3676         If Err.Number <> 0 Then pitchCount = "unreadable"
3677         Err.Clear
3678         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3681     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3683     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3688     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3689     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3691         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3693     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3695         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3697     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3699         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3701     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3702     If wantVariable And IsNumeric(pitchCount) Then
3703         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3705     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3712     doc.ClearSelection2 True
3713     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3714     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3716     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3717     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3718     HelixReadBack made, expected, label, False, 0
3719     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 10 candidates: HeightAndPitch with each region's
    ' cumulative height (the mean pitch of a region times its revolutions), or PitchAndRevolution with its revolutions; the sketch
    ' selected by Select2 or by name.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long, byHeight As Boolean
    Dim total As Double, argument As Double
3728     chosen = probeCandidate
3729     If Not IsVariableCandidate(chosen) Then chosen = "height-pitch-cumulative-height"
3730     byHeight = (Left$(chosen, 12) = "height-pitch")
3731     If byHeight Then defined = swHelixDefinedBy_HeightAndPitch Else defined = swHelixDefinedBy_PitchAndRevolution
    stepLabel = currentIdentity & ": ClearSelection2"
3733     doc.ClearSelection2 True
3734     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3735     beforeName = NewestName()
3736     If IsVariableCandidate(probeCandidate) Then probeNote = chosen & ": Helixdef " & CStr(defined) & ", region argument " & IIf(byHeight, "cumulative height", "revolutions")
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3738     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3740     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3741     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3742         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3743         If byHeight Then argument = total Else argument = regions(3 * i)
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3745         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(argument, regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3748     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3749     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3750     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
3751     Set BuildVariableHelix = made
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3756     IsVariableCandidate = (itemName = "height-pitch-cumulative-height" Or itemName = "revolution-pitch-revolutions")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3765     Set reference = curveFeature.GetSpecificFeature2()
3766     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3768     Set firstEdge = reference.GetFirstSegment()
3769     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3771     Set curveObject = firstEdge.GetCurve()
3772     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3774     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3776     values = curveObject.Evaluate2(startParameter, 1)
3777     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3778     first = LBound(values)
3779     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3780     For i = 0 To 2
3781         helixStart(i) = CDbl(values(first + i))
3782         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3784     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3785     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3786     For i = 0 To 2
3787         helixTangent(i) = helixTangent(i) / length
    Next i
3789     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3796     Set reference = curveFeature.GetSpecificFeature2()
3797     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3799     Set edge = reference.GetFirstSegment()
3800     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
3801     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
3803         count = reference.GetSegmentCount()
3804         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
3806             Set edge = reference.GetNextSegment()
3807             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
3810     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
3817     helixEndKnown = False
3818     On Error GoTo Unavailable
3819     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
3821     Set curveObject = lastEdge.GetCurve()
3822     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3824     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3826     values = curveObject.Evaluate2(endParameter, 1)
3827     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
3828     first = LBound(values)
3829     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
3830     For i = 0 To 2
3831         helixEnd(i) = CDbl(values(first + i))
3832         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
3834     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
3835     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
3836     For i = 0 To 2
3837         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
3839     helixEndKnown = True
3840     Exit Sub
Unavailable:
3842     helixEndKnown = False
3843     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
3850     Set edge = CurveEdge(curveFeature, wantEnd)
3851     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
3853         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
3856         Set vertex = edge.GetStartVertex()
    End If
3858     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3860     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3862     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3864     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3866     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3868     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
3869     If wantEnd Then
3870         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
3872         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
3880     If IsPlaneCandidate(probeCandidate) And InStr(probeCandidate, "+") > 0 Then mode = Mid$(probeCandidate, InStr(probeCandidate, "+") + 1)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3882     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
3883     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3885         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3887         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
3888         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3891         Set reference = curveFeature.GetSpecificFeature2()
3892         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
3894         count = reference.GetSegmentCount()
3895         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
3897         Set edge = reference.GetFirstSegment()
3898         For i = 1 To count
3899             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3901             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3903             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3905             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
3907             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3910         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
3911         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
3913         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
3918     IsPlaneCandidate = (itemName = "edge-start-vertex" Or itemName = "edge-start-vertex+path-segments" Or itemName = "edge-start-vertex+path-by-name" Or itemName = "curve-start-vertex" Or itemName = "edge-end-vertex" Or itemName = "origin-on-curve")
End Function

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3925     doc.SketchManager.Insert3DSketch True
3926     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
3927     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
3929     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
3930     EndEntity
3931     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3933     doc.SketchManager.Insert3DSketch True
3934     Set sketchFeature = NewestFeature()
3935     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3937     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3939     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3941     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
3943     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
3951     CurveStart curveFeature
3952     note = ""
3953     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
3954     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
3956     CurveEnd curveFeature
3957     chosen = probeCandidate
3958     If InStr(chosen, "+") > 0 Then chosen = Left$(chosen, InStr(chosen, "+") - 1)
3959     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
3961     doc.ClearSelection2 True
3962     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3963     first = swRefPlaneReferenceConstraint_Perpendicular
3964     second = swRefPlaneReferenceConstraint_Coincident
3965     If chosen = "origin-on-curve" Then
3966         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
3967         second = 0
3968         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
3970         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
3972         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
3974         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
3976     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
3977     If IsPlaneCandidate(probeCandidate) Then probeNote = probeCandidate & ": " & how
3978     summary = SelectionSummary()
3979     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3981     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
3982     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3983     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
3988     If helixStartKnown Then
3989         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
3991         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long
3999     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4001     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4002     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4003     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4004     first = LBound(matrix)
4005     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4006     If dotValue > 1# Then dotValue = 1#
4007     If dotValue < 0.000000000001 Then
4008         angle = 1.5707963267949
    Else
4010         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4012     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4014     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4017         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4018         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4019         If dotValue > 1# Then dotValue = 1#
4020         If dotValue < 0.000000000001 Then
4021             farAngle = 1.5707963267949
        Else
4023             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4025         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4027         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4028             RecordMitigation "profile-plane-through-curve-end", True, True
4029             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4030             For i = 0 To 2
4031                 helixStart(i) = helixEnd(i)
4032                 helixTangent(i) = helixEndTangent(i)
            Next i
4034             localValues = farValues
4035             angle = farAngle
4036             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4039     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4040     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4046     doc.ClearSelection2 True
4047     sketchPlane = "on_plane"
4048     Require planeFeature, "Profile plane was not built"
4049     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4051     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4053     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4058     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4059     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4060     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4067     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4069     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4071     Set centrePoint = circleSegment.GetCenterPoint2()
4072     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4074     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4076     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4078     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4080     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4082     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4083     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4085     doc.SketchAddConstraints "sgATPIERCE"
4086     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4087     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4089     doc.ClearSelection2 True
4090     Exit Sub
Skipped:
4092     reason = Err.Description
4093     On Error Resume Next
4094     RecordMitigation "pierce-relation-skipped", True, True
4095     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4096     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4098     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4102     Select Case index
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
4214     Select Case index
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
4326     Select Case index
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
4338     Select Case index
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
4450     checkFailures = ""
4451     checkReport = ""
4452     Select Case index
        Case 0
4454             ExpectVolume 6000.0#
4455             ExpectBound 0, -1, -10.0#
4456             ExpectBound 1, -1, -15.0#
4457             ExpectBound 2, -1, 0.0#
4458             ExpectBound 0, 1, 10.0#
4459             ExpectBound 1, 1, 15.0#
4460             ExpectBound 2, 1, 10.0#
        Case 1
4462             ExpectVolume 7200.0#
4463             ExpectBound 0, -1, -10.0#
4464             ExpectBound 1, -1, -15.0#
4465             ExpectBound 2, -1, 0.0#
4466             ExpectBound 0, 1, 10.0#
4467             ExpectBound 1, 1, 15.0#
4468             ExpectBound 2, 1, 12.0#
        Case 2
4470             ExpectVolume 62831.85#
4471             ExpectBound 0, -1, -30.0#
4472             ExpectBound 1, -1, -30.0#
4473             ExpectBound 2, -1, 0.0#
4474             ExpectBound 0, 1, 30.0#
4475             ExpectBound 1, 1, 30.0#
4476             ExpectBound 2, 1, 40.0#
        Case 3
4478             ExpectVolume 47123.89#
4479             ExpectBound 2, -1, 0.0#
4480             ExpectBound 2, 1, 40.0#
        Case 4
4482             ExpectVolume 5803.65#
4483             ExpectBound 0, -1, -10.0#
4484             ExpectBound 1, -1, -15.0#
4485             ExpectBound 2, -1, 0.0#
4486             ExpectBound 0, 1, 10.0#
4487             ExpectBound 1, 1, 15.0#
4488             ExpectBound 2, 1, 10.0#
        Case 5
4490             ExpectVolume 5671.7#
4491             ExpectBound 0, -1, -10.0#
4492             ExpectBound 1, -1, -15.0#
4493             ExpectBound 2, -1, 0.0#
4494             ExpectBound 0, 1, 10.0#
4495             ExpectBound 1, 1, 15.0#
4496             ExpectBound 2, 1, 10.0#
        Case 6
4498             ExpectVolume 5991.42#
4499             ExpectBound 0, -1, -10.0#
4500             ExpectBound 1, -1, -15.0#
4501             ExpectBound 2, -1, 0.0#
4502             ExpectBound 0, 1, 10.0#
4503             ExpectBound 1, 1, 15.0#
4504             ExpectBound 2, 1, 10.0#
        Case 7
4506             ExpectVolume 5980.69#
4507             ExpectBound 0, -1, -10.0#
4508             ExpectBound 1, -1, -15.0#
4509             ExpectBound 2, -1, 0.0#
4510             ExpectBound 0, 1, 10.0#
4511             ExpectBound 1, 1, 15.0#
4512             ExpectBound 2, 1, 10.0#
        Case 8
4514             ExpectVolume 5982.83#
4515             ExpectBound 0, -1, -10.0#
4516             ExpectBound 1, -1, -15.0#
4517             ExpectBound 2, -1, 0.0#
4518             ExpectBound 0, 1, 10.0#
4519             ExpectBound 1, 1, 15.0#
4520             ExpectBound 2, 1, 10.0#
        Case 9
4522             ExpectBound 0, -1, -10.0#
4523             ExpectBound 1, -1, -15.0#
4524             ExpectBound 2, -1, 0.0#
4525             ExpectBound 0, 1, 10.0#
4526             ExpectBound 1, 1, 15.0#
4527             ExpectBound 2, 1, 10.0#
        Case 10
4529             ExpectBound 0, -1, -10.0#
4530             ExpectBound 1, -1, -15.0#
4531             ExpectBound 2, -1, 0.0#
4532             ExpectBound 0, 1, 10.0#
4533             ExpectBound 1, 1, 15.0#
4534             ExpectBound 2, 1, 10.0#
        Case 11
4536             ExpectVolume 5990.0#
4537             ExpectBound 0, -1, -10.0#
4538             ExpectBound 1, -1, -15.0#
4539             ExpectBound 2, -1, 0.0#
4540             ExpectBound 0, 1, 10.0#
4541             ExpectBound 1, 1, 15.0#
4542             ExpectBound 2, 1, 10.0#
        Case 12
4544             ExpectVolume 5977.5#
4545             ExpectBound 0, -1, -10.0#
4546             ExpectBound 1, -1, -15.0#
4547             ExpectBound 2, -1, 0.0#
4548             ExpectBound 0, 1, 10.0#
4549             ExpectBound 1, 1, 15.0#
4550             ExpectBound 2, 1, 10.0#
        Case 13
4552             ExpectVolume 5980.0#
4553             ExpectBound 0, -1, -10.0#
4554             ExpectBound 1, -1, -15.0#
4555             ExpectBound 2, -1, 0.0#
4556             ExpectBound 0, 1, 10.0#
4557             ExpectBound 1, 1, 15.0#
4558             ExpectBound 2, 1, 10.0#
        Case 14
4560             ExpectVolume 5980.0#
4561             ExpectBound 0, -1, -10.0#
4562             ExpectBound 1, -1, -15.0#
4563             ExpectBound 2, -1, 0.0#
4564             ExpectBound 0, 1, 10.0#
4565             ExpectBound 1, 1, 15.0#
4566             ExpectBound 2, 1, 10.0#
        Case 15
4568             ExpectVolume 5976.91#
4569             ExpectBound 0, -1, -10.0#
4570             ExpectBound 1, -1, -15.0#
4571             ExpectBound 2, -1, 0.0#
4572             ExpectBound 0, 1, 10.0#
4573             ExpectBound 1, 1, 15.0#
4574             ExpectBound 2, 1, 10.0#
        Case 16
4576             ExpectVolume 5976.91#
4577             ExpectBound 0, -1, -10.0#
4578             ExpectBound 1, -1, -15.0#
4579             ExpectBound 2, -1, 0.0#
4580             ExpectBound 0, 1, 10.0#
4581             ExpectBound 1, 1, 15.0#
4582             ExpectBound 2, 1, 10.0#
        Case 17
4584             ExpectVolume 2098.5#
4585             ExpectBound 0, -1, -10.0#
4586             ExpectBound 1, -1, -15.0#
4587             ExpectBound 2, -1, 0.0#
4588             ExpectBound 0, 1, 10.0#
4589             ExpectBound 1, 1, 15.0#
4590             ExpectBound 2, 1, 10.0#
        Case 18
4592             ExpectVolume 2672.0#
4593             ExpectBound 0, -1, -10.0#
4594             ExpectBound 1, -1, -15.0#
4595             ExpectBound 2, -1, 0.0#
4596             ExpectBound 0, 1, 10.0#
4597             ExpectBound 1, 1, 15.0#
4598             ExpectBound 2, 1, 10.0#
        Case 19
4600             ExpectVolume 11623.01#
4601             ExpectBound 0, -1, 0.0#
4602             ExpectBound 1, -1, 0.0#
4603             ExpectBound 2, -1, 0.0#
4604             ExpectBound 0, 1, 60.0#
4605             ExpectBound 1, 1, 40.0#
4606             ExpectBound 2, 1, 5.0#
        Case 20
4608             ExpectVolume 11497.35#
4609             ExpectBound 0, -1, 0.0#
4610             ExpectBound 1, -1, 0.0#
4611             ExpectBound 2, -1, 0.0#
4612             ExpectBound 0, 1, 60.0#
4613             ExpectBound 1, 1, 40.0#
4614             ExpectBound 2, 1, 5.0#
        Case 21
4616             ExpectVolume 13288.94#
4617             ExpectBound 0, -1, -30.0#
4618             ExpectBound 1, -1, -30.0#
4619             ExpectBound 2, -1, 0.0#
4620             ExpectBound 0, 1, 30.0#
4621             ExpectBound 1, 1, 30.0#
4622             ExpectBound 2, 1, 5.0#
        Case 22
4624             ExpectVolume 13006.19#
4625             ExpectBound 0, -1, -30.0#
4626             ExpectBound 1, -1, -30.0#
4627             ExpectBound 2, -1, 0.0#
4628             ExpectBound 0, 1, 30.0#
4629             ExpectBound 1, 1, 30.0#
4630             ExpectBound 2, 1, 5.0#
        Case 23
4632             ExpectVolume 6250.0#
4633             ExpectBound 0, -1, -10.0#
4634             ExpectBound 1, -1, -20.0#
4635             ExpectBound 2, -1, 0.0#
4636             ExpectBound 0, 1, 10.0#
4637             ExpectBound 1, 1, 20.0#
4638             ExpectBound 2, 1, 10.0#
        Case 24
4640             ExpectVolume 6300.0#
4641             ExpectBound 0, -1, -10.0#
4642             ExpectBound 1, -1, -20.0#
4643             ExpectBound 2, -1, 0.0#
4644             ExpectBound 0, 1, 10.0#
4645             ExpectBound 1, 1, 20.0#
4646             ExpectBound 2, 1, 10.0#
        Case 25
4648             ExpectVolume 825.71#
        Case 26
4650             ExpectVolume 1290.17#
        Case 27
4652             ExpectBound 0, -1, -10.0#
4653             ExpectBound 1, -1, -10.0#
4654             ExpectBound 2, -1, 0.0#
4655             ExpectBound 0, 1, 10.0#
4656             ExpectBound 1, 1, 10.0#
4657             ExpectBound 2, 1, 30.0#
        Case 28
4659             ExpectBound 0, -1, -10.0#
4660             ExpectBound 1, -1, -10.0#
4661             ExpectBound 2, -1, 0.0#
4662             ExpectBound 0, 1, 10.0#
4663             ExpectBound 1, 1, 10.0#
4664             ExpectBound 2, 1, 40.0#
        Case 29
4666             ExpectVolume 6000.0#
4667             ExpectSize 0, 20.0#
4668             ExpectSize 1, 30.0#
4669             ExpectSize 2, 10.0#
        Case 30
4671             ExpectVolume 9375.0#
4672             ExpectSize 0, 25.0#
4673             ExpectSize 1, 30.0#
4674             ExpectSize 2, 12.5#
        Case 31
4676             ExpectVolume 392.7#
4677             ExpectBound 0, -1, -5.0#
4678             ExpectBound 1, -1, -5.0#
4679             ExpectBound 2, -1, 15.0#
4680             ExpectBound 0, 1, 5.0#
4681             ExpectBound 1, 1, 5.0#
4682             ExpectBound 2, 1, 20.0#
        Case 32
4684             ExpectVolume 392.7#
4685             ExpectBound 0, -1, -5.0#
4686             ExpectBound 1, -1, -5.0#
4687             ExpectBound 2, -1, 20.0#
4688             ExpectBound 0, 1, 5.0#
4689             ExpectBound 1, 1, 5.0#
4690             ExpectBound 2, 1, 25.0#
        Case 33
4692             ExpectVolume 299.43#
        Case 34
4694             ExpectVolume 318.09#
        Case 35
4696             ExpectVolume 6000.0#
4697             ExpectBound 0, -1, -10.0#
4698             ExpectBound 1, -1, -15.0#
4699             ExpectBound 2, -1, 0.0#
4700             ExpectBound 0, 1, 10.0#
4701             ExpectBound 1, 1, 15.0#
4702             ExpectBound 2, 1, 10.0#
        Case 36
4704             ExpectVolume 6000.0#
4705             ExpectBound 0, -1, -10.0#
4706             ExpectBound 1, -1, -15.0#
4707             ExpectBound 2, -1, 0.0#
4708             ExpectBound 0, 1, 10.0#
4709             ExpectBound 1, 1, 15.0#
4710             ExpectBound 2, 1, 10.0#
        Case 37
4712             ExpectVolume 392.7#
4713             ExpectSize 0, 5.0#
4714             ExpectSize 1, 5.0#
4715             ExpectSize 2, 20.0#
        Case 38
4717             ExpectVolume 12000.0#
4718             ExpectBound 0, -1, 0.0#
4719             ExpectBound 1, -1, 0.0#
4720             ExpectBound 2, -1, 0.0#
4721             ExpectBound 0, 1, 100.0#
4722             ExpectBound 1, 1, 60.0#
4723             ExpectBound 2, 1, 2.0#
4724             ExpectSheet "bend_radius", 1.0#
4725             ExpectSheet "k_factor", 0.44#
4726             ExpectSheet "thickness", 2.0#
        Case 39
4728             ExpectVolume 15000.0#
4729             ExpectBound 0, -1, 0.0#
4730             ExpectBound 1, -1, 0.0#
4731             ExpectBound 2, -1, 0.0#
4732             ExpectBound 0, 1, 100.0#
4733             ExpectBound 1, 1, 60.0#
4734             ExpectBound 2, 1, 2.5#
4735             ExpectSheet "bend_radius", 1.0#
4736             ExpectSheet "k_factor", 0.44#
4737             ExpectSheet "thickness", 2.5#
        Case 40
4739             ExpectVolume 15428.32#
4740             ExpectBound 0, -1, 0.0#
4741             ExpectBound 1, -1, 0.0#
4742             ExpectBound 2, -1, 0.0#
4743             ExpectBound 0, 1, 100.0#
4744             ExpectBound 2, 1, 20.0#
4745             ExpectSheet "bend_radius", 1.0#
4746             ExpectSheet "k_factor", 0.44#
4747             ExpectSheet "thickness", 2.0#
        Case 41
4749             ExpectVolume 16428.32#
4750             ExpectBound 0, -1, 0.0#
4751             ExpectBound 1, -1, 0.0#
4752             ExpectBound 2, -1, 0.0#
4753             ExpectBound 0, 1, 100.0#
4754             ExpectBound 2, 1, 25.0#
4755             ExpectSheet "bend_radius", 1.0#
4756             ExpectSheet "k_factor", 0.44#
4757             ExpectSheet "thickness", 2.0#
        Case 42
4759             ExpectSheet "bend_radius", 1.0#
4760             ExpectSheet "k_factor", 0.44#
4761             ExpectSheet "thickness", 2.0#
        Case 43
4763             ExpectSheet "bend_radius", 1.0#
4764             ExpectSheet "k_factor", 0.44#
4765             ExpectSheet "thickness", 2.0#
        Case 44
4767             ExpectSheet "bend_radius", 1.0#
4768             ExpectSheet "k_factor", 0.44#
4769             ExpectSheet "thickness", 2.0#
        Case 45
4771             ExpectBound 0, -1, 0.0#
4772             ExpectBound 1, -1, 0.0#
4773             ExpectBound 2, -1, 0.0#
4774             ExpectBound 0, 1, 100.0#
4775             ExpectBound 2, 1, 20.0#
4776             ExpectSheet "bend_radius", 1.0#
4777             ExpectSheet "k_factor", 0.44#
4778             ExpectSheet "thickness", 2.0#
        Case 46
4780             ExpectBound 0, -1, 0.0#
4781             ExpectBound 1, -1, 0.0#
4782             ExpectBound 2, -1, 0.0#
4783             ExpectBound 0, 1, 100.0#
4784             ExpectBound 2, 1, 20.0#
4785             ExpectSheet "bend_radius", 1.0#
4786             ExpectSheet "k_factor", 0.44#
4787             ExpectSheet "thickness", 2.0#
        Case 47
4789             ExpectVolume 15428.32#
4790             ExpectBound 0, -1, 0.0#
4791             ExpectBound 1, -1, 0.0#
4792             ExpectBound 2, -1, 0.0#
4793             ExpectBound 0, 1, 100.0#
4794             ExpectBound 2, 1, 20.0#
4795             ExpectSheet "bend_radius", 1.0#
4796             ExpectSheet "k_factor", 0.44#
4797             ExpectSheet "thickness", 2.0#
        Case 49
4799             ExpectBound 0, -1, 0.0#
4800             ExpectBound 1, -1, 0.0#
4801             ExpectBound 2, -1, 0.0#
4802             ExpectBound 2, 1, 20.0#
4803             ExpectSheet "bend_radius", 1.0#
4804             ExpectSheet "k_factor", 0.44#
4805             ExpectSheet "thickness", 2.0#
        Case 50
4807             ExpectBound 0, -1, 0.0#
4808             ExpectBound 1, -1, 0.0#
4809             ExpectBound 2, -1, 0.0#
4810             ExpectBound 2, 1, 20.0#
4811             ExpectSheet "bend_radius", 1.0#
4812             ExpectSheet "k_factor", 0.44#
4813             ExpectSheet "thickness", 2.0#
        Case 51
4815             ExpectBound 0, -1, 0.0#
4816             ExpectBound 1, -1, 0.0#
4817             ExpectBound 2, -1, 0.0#
4818             ExpectBound 2, 1, 20.0#
4819             ExpectSheet "bend_radius", 1.0#
4820             ExpectSheet "k_factor", 0.44#
4821             ExpectSheet "thickness", 2.0#
        Case 52
4823             ExpectBound 0, -1, 0.0#
4824             ExpectBound 1, -1, 0.0#
4825             ExpectBound 2, -1, 0.0#
4826             ExpectBound 2, 1, 20.0#
4827             ExpectSheet "bend_radius", 1.0#
4828             ExpectSheet "k_factor", 0.44#
4829             ExpectSheet "thickness", 2.0#
        Case 53
4831             ExpectBound 0, -1, 0.0#
4832             ExpectBound 1, -1, 0.0#
4833             ExpectBound 2, -1, 0.0#
4834             ExpectBound 2, 1, 20.0#
4835             ExpectSheet "bend_radius", 1.0#
4836             ExpectSheet "k_factor", 0.44#
4837             ExpectSheet "thickness", 2.0#
        Case 54
4839             ExpectBound 0, -1, 0.0#
4840             ExpectBound 1, -1, 0.0#
4841             ExpectBound 2, -1, 0.0#
4842             ExpectBound 2, 1, 20.0#
4843             ExpectSheet "bend_radius", 1.0#
4844             ExpectSheet "k_factor", 0.44#
4845             ExpectSheet "thickness", 2.0#
        Case 55
4847             ExpectVolume 16970.8#
4848             ExpectSheet "bend_radius", 1.0#
4849             ExpectSheet "k_factor", 0.44#
4850             ExpectSheet "thickness", 2.0#
        Case 56
4852             ExpectVolume 17027.88#
4853             ExpectSheet "bend_radius", 1.0#
4854             ExpectSheet "k_factor", 0.44#
4855             ExpectSheet "thickness", 2.0#
        Case 60
4857             ExpectVolume 16970.8#
4858             ExpectSheet "bend_radius", 1.0#
4859             ExpectSheet "k_factor", 0.44#
4860             ExpectSheet "thickness", 2.0#
        Case 61
4862             ExpectSheet "bend_radius", 1.0#
4863             ExpectSheet "k_factor", 0.44#
4864             ExpectSheet "thickness", 2.0#
        Case 62
4866             ExpectBound 0, -1, 0.0#
4867             ExpectBound 1, -1, 0.0#
4868             ExpectBound 2, -1, 0.0#
4869             ExpectBound 2, 1, 20.0#
4870             ExpectSheet "bend_radius", 1.0#
4871             ExpectSheet "k_factor", 0.44#
4872             ExpectSheet "thickness", 2.0#
        Case 63
4874             ExpectVolume 15428.32#
4875             ExpectSheet "bend_radius", 1.0#
4876             ExpectSheet "k_factor", 0.44#
4877             ExpectSheet "thickness", 2.0#
        Case 64
4879             ExpectVolume 15428.32#
4880             ExpectSheet "bend_radius", 1.0#
4881             ExpectSheet "k_factor", 0.44#
4882             ExpectSheet "thickness", 2.0#
        Case 65
4884             ExpectVolume 15428.32#
4885             ExpectSheet "bend_radius", 1.0#
4886             ExpectSheet "k_factor", 0.44#
4887             ExpectSheet "thickness", 2.0#
        Case 66
4889             ExpectVolume 15428.32#
4890             ExpectSheet "bend_radius", 1.0#
4891             ExpectSheet "k_factor", 0.44#
4892             ExpectSheet "thickness", 2.0#
        Case 67
4894             ExpectVolume 11996.14#
4895             ExpectBound 0, -1, 0.0#
4896             ExpectBound 1, -1, 0.0#
4897             ExpectBound 2, -1, 0.0#
4898             ExpectBound 0, 1, 100.0#
4899             ExpectBound 1, 1, 60.0#
4900             ExpectBound 2, 1, 2.0#
4901             ExpectSheet "bend_radius", 1.0#
4902             ExpectSheet "k_factor", 0.44#
4903             ExpectSheet "thickness", 2.0#
        Case 68
4905             ExpectVolume 11989.27#
4906             ExpectBound 0, -1, 0.0#
4907             ExpectBound 1, -1, 0.0#
4908             ExpectBound 2, -1, 0.0#
4909             ExpectBound 0, 1, 100.0#
4910             ExpectBound 1, 1, 60.0#
4911             ExpectBound 2, 1, 2.0#
4912             ExpectSheet "bend_radius", 1.0#
4913             ExpectSheet "k_factor", 0.44#
4914             ExpectSheet "thickness", 2.0#
        Case 69
4916             ExpectVolume 11984.55#
4917             ExpectBound 0, -1, 0.0#
4918             ExpectBound 1, -1, 0.0#
4919             ExpectBound 2, -1, 0.0#
4920             ExpectBound 0, 1, 100.0#
4921             ExpectBound 1, 1, 60.0#
4922             ExpectBound 2, 1, 2.0#
4923             ExpectSheet "bend_radius", 1.0#
4924             ExpectSheet "k_factor", 0.44#
4925             ExpectSheet "thickness", 2.0#
        Case 70
4927             ExpectVolume 11943.45#
4928             ExpectBound 0, -1, 0.0#
4929             ExpectBound 1, -1, 0.0#
4930             ExpectBound 2, -1, 0.0#
4931             ExpectBound 0, 1, 100.0#
4932             ExpectBound 1, 1, 60.0#
4933             ExpectBound 2, 1, 2.0#
4934             ExpectSheet "bend_radius", 1.0#
4935             ExpectSheet "k_factor", 0.44#
4936             ExpectSheet "thickness", 2.0#
        Case 71
4938             ExpectVolume 11830.35#
4939             ExpectBound 0, -1, 0.0#
4940             ExpectBound 1, -1, 0.0#
4941             ExpectBound 2, -1, 0.0#
4942             ExpectBound 0, 1, 100.0#
4943             ExpectBound 1, 1, 60.0#
4944             ExpectBound 2, 1, 2.0#
4945             ExpectSheet "bend_radius", 1.0#
4946             ExpectSheet "k_factor", 0.44#
4947             ExpectSheet "thickness", 2.0#
        Case 72
4949             ExpectVolume 11660.71#
4950             ExpectBound 0, -1, 0.0#
4951             ExpectBound 1, -1, 0.0#
4952             ExpectBound 2, -1, 0.0#
4953             ExpectBound 0, 1, 100.0#
4954             ExpectBound 1, 1, 60.0#
4955             ExpectBound 2, 1, 2.0#
4956             ExpectSheet "bend_radius", 1.0#
4957             ExpectSheet "k_factor", 0.44#
4958             ExpectSheet "thickness", 2.0#
        Case 73
4960             ExpectVolume 11660.71#
4961             ExpectBound 0, -1, 0.0#
4962             ExpectBound 1, -1, 0.0#
4963             ExpectBound 2, -1, 0.0#
4964             ExpectBound 0, 1, 100.0#
4965             ExpectBound 1, 1, 60.0#
4966             ExpectBound 2, 1, 2.0#
4967             ExpectSheet "bend_radius", 1.0#
4968             ExpectSheet "k_factor", 0.44#
4969             ExpectSheet "thickness", 2.0#
        Case 97
4971             ExpectVolume 792.06#
4972             ExpectBound 0, -1, -11.0#
4973             ExpectBound 1, -1, -0.997#
4974             ExpectBound 2, -1, -11.0#
4975             ExpectBound 0, 1, 11.0#
4976             ExpectBound 1, 1, 20.997#
4977             ExpectBound 2, 1, 11.0#
        Case 98
4979             ExpectVolume 792.06#
4980             ExpectBound 0, -1, -11.0#
4981             ExpectBound 1, -1, -20.997#
4982             ExpectBound 2, -1, -11.0#
4983             ExpectBound 0, 1, 11.0#
4984             ExpectBound 1, 1, 0.997#
4985             ExpectBound 2, 1, 11.0#
        Case 99
4987             ExpectVolume 792.06#
4988             ExpectBound 0, -1, -11.0#
4989             ExpectBound 1, -1, -0.997#
4990             ExpectBound 2, -1, -11.0#
4991             ExpectBound 0, 1, 11.0#
4992             ExpectBound 1, 1, 20.997#
4993             ExpectBound 2, 1, 11.0#
        Case 100
4995             ExpectVolume 792.06#
4996             ExpectBound 0, -1, -11.0#
4997             ExpectBound 1, -1, -0.997#
4998             ExpectBound 2, -1, -11.0#
4999             ExpectBound 0, 1, 11.0#
5000             ExpectBound 1, 1, 20.997#
5001             ExpectBound 2, 1, 11.0#
        Case 101
5003             ExpectVolume 792.06#
5004             ExpectBound 0, -1, -11.0#
5005             ExpectBound 1, -1, -0.997#
5006             ExpectBound 2, -1, -11.0#
5007             ExpectBound 0, 1, 11.0#
5008             ExpectBound 1, 1, 20.997#
5009             ExpectBound 2, 1, 11.0#
        Case 102
5011             ExpectVolume 1580.51#
5012             ExpectBound 1, -1, -1.0#
5013             ExpectBound 1, 1, 1.0#
5014             ExpectSize 0, 59.512#
5015             ExpectSize 1, 2.0#
5016             ExpectSize 2, 57.023#
        Case 103
5018             ExpectBound 1, -1, -0.997#
5019             ExpectBound 1, 1, 20.998#
5020             ExpectSize 0, 28.612#
5021             ExpectSize 1, 21.995#
5022             ExpectSize 2, 28.173#
        Case 104
5024             ExpectBound 0, -1, -11.0#
5025             ExpectBound 1, -1, -0.997#
5026             ExpectBound 2, -1, -11.0#
5027             ExpectBound 0, 1, 11.0#
5028             ExpectBound 2, 1, 11.0#
        Case 105
5030             ExpectVolume 9608.63#
5031             ExpectBound 0, -1, 0.0#
5032             ExpectBound 1, -1, 0.0#
5033             ExpectBound 2, -1, 0.0#
5034             ExpectBound 0, 1, 40.0#
5035             ExpectBound 1, 1, 30.0#
5036             ExpectBound 2, 1, 30.0#
    End Select
5038     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5042     Select Case index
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
5069     Select Case index
        Case 9
5071             If number = 1 Then CandidateName = "legacy-routes"
5072             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
5073             If number = 3 Then CandidateName = "featurefillet-newer-api"
5074             If number = 4 Then CandidateName = "featuredata-no-access"
        Case 10
5076             If number = 1 Then CandidateName = "legacy-routes"
5077             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
5078             If number = 3 Then CandidateName = "featurefillet-newer-api"
5079             If number = 4 Then CandidateName = "featuredata-no-access"
        Case 49
5081             If number = 1 Then CandidateName = "length-less-thickness"
5082             If number = 2 Then CandidateName = "profile-less-thickness"
5083             If number = 3 Then CandidateName = "offset-less-thickness"
5084             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5086             If number = 1 Then CandidateName = "length-less-thickness"
5087             If number = 2 Then CandidateName = "profile-less-thickness"
5088             If number = 3 Then CandidateName = "offset-less-thickness"
5089             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5091             If number = 1 Then CandidateName = "length-less-thickness"
5092             If number = 2 Then CandidateName = "profile-less-thickness"
5093             If number = 3 Then CandidateName = "offset-less-thickness"
5094             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5096             If number = 1 Then CandidateName = "length-less-thickness"
5097             If number = 2 Then CandidateName = "profile-less-thickness"
5098             If number = 3 Then CandidateName = "offset-less-thickness"
5099             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5101             If number = 1 Then CandidateName = "length-less-thickness"
5102             If number = 2 Then CandidateName = "profile-less-thickness"
5103             If number = 3 Then CandidateName = "offset-less-thickness"
5104             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5106             If number = 1 Then CandidateName = "length-less-thickness"
5107             If number = 2 Then CandidateName = "profile-less-thickness"
5108             If number = 3 Then CandidateName = "offset-less-thickness"
5109             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5111             If number = 1 Then CandidateName = "reverse-false"
5112             If number = 2 Then CandidateName = "reverse-true"
5113             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5114             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5116             If number = 1 Then CandidateName = "reverse-false"
5117             If number = 2 Then CandidateName = "reverse-true"
5118             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5119             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5121             If number = 1 Then CandidateName = "reverse-false"
5122             If number = 2 Then CandidateName = "reverse-true"
5123             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5124             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5126             If number = 1 Then CandidateName = "reverse-false"
5127             If number = 2 Then CandidateName = "reverse-true"
5128             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5129             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5131             If number = 1 Then CandidateName = "length-less-thickness"
5132             If number = 2 Then CandidateName = "profile-less-thickness"
5133             If number = 3 Then CandidateName = "offset-less-thickness"
5134             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5136             If number = 1 Then CandidateName = "edge-distance-align1"
5137             If number = 2 Then CandidateName = "edge-distance-align2"
5138             If number = 3 Then CandidateName = "face-distance-align1"
5139             If number = 4 Then CandidateName = "face-distance-align2"
5140             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5142             If number = 1 Then CandidateName = "edge-start-vertex"
5143             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5144             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5145             If number = 4 Then CandidateName = "curve-start-vertex"
5146             If number = 5 Then CandidateName = "edge-end-vertex"
5147             If number = 6 Then CandidateName = "origin-on-curve"
        Case 98
5149             If number = 1 Then CandidateName = "edge-start-vertex"
5150             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5151             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5152             If number = 4 Then CandidateName = "curve-start-vertex"
5153             If number = 5 Then CandidateName = "edge-end-vertex"
5154             If number = 6 Then CandidateName = "origin-on-curve"
        Case 99
5156             If number = 1 Then CandidateName = "edge-start-vertex"
5157             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5158             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5159             If number = 4 Then CandidateName = "curve-start-vertex"
5160             If number = 5 Then CandidateName = "edge-end-vertex"
5161             If number = 6 Then CandidateName = "origin-on-curve"
        Case 100
5163             If number = 1 Then CandidateName = "edge-start-vertex"
5164             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5165             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5166             If number = 4 Then CandidateName = "curve-start-vertex"
5167             If number = 5 Then CandidateName = "edge-end-vertex"
5168             If number = 6 Then CandidateName = "origin-on-curve"
        Case 101
5170             If number = 1 Then CandidateName = "edge-start-vertex"
5171             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5172             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5173             If number = 4 Then CandidateName = "curve-start-vertex"
5174             If number = 5 Then CandidateName = "edge-end-vertex"
5175             If number = 6 Then CandidateName = "origin-on-curve"
        Case 102
5177             If number = 1 Then CandidateName = "edge-start-vertex"
5178             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5179             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5180             If number = 4 Then CandidateName = "curve-start-vertex"
5181             If number = 5 Then CandidateName = "edge-end-vertex"
5182             If number = 6 Then CandidateName = "origin-on-curve"
        Case 103
5184             If number = 1 Then CandidateName = "edge-start-vertex"
5185             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5186             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5187             If number = 4 Then CandidateName = "curve-start-vertex"
5188             If number = 5 Then CandidateName = "edge-end-vertex"
5189             If number = 6 Then CandidateName = "origin-on-curve"
        Case 104
5191             If number = 1 Then CandidateName = "height-pitch-cumulative-height"
5192             If number = 2 Then CandidateName = "revolution-pitch-revolutions"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5197     Select Case index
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
5309     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5313     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5319     Select Case index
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
5395             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5396             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5398             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5399             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5401             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5402             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5404             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5405             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5407             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5408             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5410             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5411             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5413             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5414             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5416             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5417             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5419             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5420             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5422             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5423             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5425             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5426             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5428             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5429             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5431             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5432             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5434             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5435             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5437             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5438             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5440             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5441             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5443             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5444             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5446             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5447             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5449             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5450             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5452             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5453             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5455             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5456             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5458             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5459             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5461             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5462             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5473             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5478     Select Case index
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
5511     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5512     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5514     doc.ClearSelection2 True
5515     StartSketch "XY", Nothing, 0.0#
5516     p = LocalPoint(0.0#, 0.0#, 0.0#)
5517     q = p
5518     p(0) = p(0) - 0.01#
5519     p(1) = p(1) - 0.015#
5520     q(0) = q(0) + 0.01#
5521     q(1) = q(1) + 0.015#
5522     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5523     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5525     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5526     EndEntity
5527     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5528     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5529     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5531     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5533     doc.SketchManager.InsertSketch True
5534     Set feature = NewestFeature()
5535     Remember "0", feature
5536     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5539     doc.ClearSelection2 True
5540     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5542     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5544     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5545     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5553     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5556     doc.ClearSelection2 True
5557     StartSketch "XY", Nothing, 0.0#
5558     p = LocalPoint(0.0#, 0.0#, 0.0#)
5559     q = p
5560     p(0) = p(0) - 0.01#
5561     p(1) = p(1) - 0.015#
5562     q(0) = q(0) + 0.01#
5563     q(1) = q(1) + 0.015#
5564     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5565     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5567     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5568     EndEntity
5569     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5570     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5571     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5573     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5575     doc.SketchManager.InsertSketch True
5576     Set feature = NewestFeature()
5577     Remember "0", feature
5578     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5581     doc.ClearSelection2 True
5582     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5584     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5586     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5587     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5596     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5599     doc.ClearSelection2 True
5600     StartSketch "XZ", Nothing, 0.0#
5601     p = LocalPoint(0.02#, 0.0#, 0.0#)
5602     q = LocalPoint(0.03#, 0.0#, 0.04#)
5603     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5604     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5606     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5607     EndEntity
5608     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5609     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5610     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5612     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5614     doc.SketchManager.InsertSketch True
5615     Set feature = NewestFeature()
5616     Remember "0", feature
5617     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5620     doc.ClearSelection2 True
5621     Set feature = Ref("last")
5622     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5624     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5626     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5628     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5630     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5631     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5640     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5641     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5643     doc.ClearSelection2 True
5644     StartSketch "XZ", Nothing, 0.0#
5645     p = LocalPoint(0.02#, 0.0#, 0.0#)
5646     q = LocalPoint(0.03#, 0.0#, 0.04#)
5647     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5648     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5650     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5651     EndEntity
5652     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5653     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5654     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5656     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5658     doc.SketchManager.InsertSketch True
5659     Set feature = NewestFeature()
5660     Remember "0", feature
5661     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5664     doc.ClearSelection2 True
5665     Set feature = Ref("last")
5666     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5668     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5670     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5672     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5674     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5675     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5684     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5685     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5687     doc.ClearSelection2 True
5688     StartSketch "XY", Nothing, 0.0#
5689     p = LocalPoint(0.0#, 0.0#, 0.0#)
5690     q = p
5691     p(0) = p(0) - 0.01#
5692     p(1) = p(1) - 0.015#
5693     q(0) = q(0) + 0.01#
5694     q(1) = q(1) + 0.015#
5695     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5696     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5698     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5699     EndEntity
5700     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5701     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5702     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5704     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5706     doc.SketchManager.InsertSketch True
5707     Set feature = NewestFeature()
5708     Remember "0", feature
5709     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5712     doc.ClearSelection2 True
5713     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5715     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5717     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5718     Remember "1", feature
5719     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5722     doc.ClearSelection2 True
5723     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5724     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5726     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5727     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5736     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5739     doc.ClearSelection2 True
5740     StartSketch "XY", Nothing, 0.0#
5741     p = LocalPoint(0.0#, 0.0#, 0.0#)
5742     q = p
5743     p(0) = p(0) - 0.01#
5744     p(1) = p(1) - 0.015#
5745     q(0) = q(0) + 0.01#
5746     q(1) = q(1) + 0.015#
5747     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5748     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5750     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5751     EndEntity
5752     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5753     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5754     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5756     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5758     doc.SketchManager.InsertSketch True
5759     Set feature = NewestFeature()
5760     Remember "0", feature
5761     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5762     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5764     doc.ClearSelection2 True
5765     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5767     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5769     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5770     Remember "1", feature
5771     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5774     doc.ClearSelection2 True
5775     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5776     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5778     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5779     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5787     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5790     doc.ClearSelection2 True
5791     StartSketch "XY", Nothing, 0.0#
5792     p = LocalPoint(0.0#, 0.0#, 0.0#)
5793     q = p
5794     p(0) = p(0) - 0.01#
5795     p(1) = p(1) - 0.015#
5796     q(0) = q(0) + 0.01#
5797     q(1) = q(1) + 0.015#
5798     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5799     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5801     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5802     EndEntity
5803     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5804     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5805     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5807     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5809     doc.SketchManager.InsertSketch True
5810     Set feature = NewestFeature()
5811     Remember "0", feature
5812     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5813     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5815     doc.ClearSelection2 True
5816     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5818     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5820     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5821     Remember "1", feature
5822     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5825     doc.ClearSelection2 True
5826     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5828     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5829     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5830     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5838     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5839     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5841     doc.ClearSelection2 True
5842     StartSketch "XY", Nothing, 0.0#
5843     p = LocalPoint(0.0#, 0.0#, 0.0#)
5844     q = p
5845     p(0) = p(0) - 0.01#
5846     p(1) = p(1) - 0.015#
5847     q(0) = q(0) + 0.01#
5848     q(1) = q(1) + 0.015#
5849     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5850     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5852     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5853     EndEntity
5854     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5855     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5856     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5858     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5860     doc.SketchManager.InsertSketch True
5861     Set feature = NewestFeature()
5862     Remember "0", feature
5863     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5866     doc.ClearSelection2 True
5867     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5869     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5871     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5872     Remember "1", feature
5873     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5876     doc.ClearSelection2 True
5877     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5879     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5880     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5881     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5889     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5892     doc.ClearSelection2 True
5893     StartSketch "XY", Nothing, 0.0#
5894     p = LocalPoint(0.0#, 0.0#, 0.0#)
5895     q = p
5896     p(0) = p(0) - 0.01#
5897     p(1) = p(1) - 0.015#
5898     q(0) = q(0) + 0.01#
5899     q(1) = q(1) + 0.015#
5900     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5901     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5903     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5904     EndEntity
5905     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5906     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5907     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5909     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5911     doc.SketchManager.InsertSketch True
5912     Set feature = NewestFeature()
5913     Remember "0", feature
5914     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5917     doc.ClearSelection2 True
5918     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5920     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5922     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5923     Remember "1", feature
5924     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5927     doc.ClearSelection2 True
5928     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5929     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5931     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5932     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5933     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5943     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5944     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5946     doc.ClearSelection2 True
5947     StartSketch "XY", Nothing, 0.0#
5948     p = LocalPoint(0.0#, 0.0#, 0.0#)
5949     q = p
5950     p(0) = p(0) - 0.01#
5951     p(1) = p(1) - 0.015#
5952     q(0) = q(0) + 0.01#
5953     q(1) = q(1) + 0.015#
5954     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5955     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5957     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5958     EndEntity
5959     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5960     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5961     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5963     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5965     doc.SketchManager.InsertSketch True
5966     Set feature = NewestFeature()
5967     Remember "0", feature
5968     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5971     doc.ClearSelection2 True
5972     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5974     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5976     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5977     Remember "1", feature
5978     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5979     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5981     doc.ClearSelection2 True
5982     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5983     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5984     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
5985         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5986         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5988         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5989         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5990         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
5992         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
5994     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5995     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6005     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6008     doc.ClearSelection2 True
6009     StartSketch "XY", Nothing, 0.0#
6010     p = LocalPoint(0.0#, 0.0#, 0.0#)
6011     q = p
6012     p(0) = p(0) - 0.01#
6013     p(1) = p(1) - 0.015#
6014     q(0) = q(0) + 0.01#
6015     q(1) = q(1) + 0.015#
6016     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6017     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6019     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6020     EndEntity
6021     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6022     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6023     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6025     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6027     doc.SketchManager.InsertSketch True
6028     Set feature = NewestFeature()
6029     Remember "0", feature
6030     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6033     doc.ClearSelection2 True
6034     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6036     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6038     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6039     Remember "1", feature
6040     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6041     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6043     doc.ClearSelection2 True
6044     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6045     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6046     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
6047         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6048         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6050         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6051         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6052         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6054         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6056     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6057     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6065     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6066     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6068     doc.ClearSelection2 True
6069     StartSketch "XY", Nothing, 0.0#
6070     p = LocalPoint(0.0#, 0.0#, 0.0#)
6071     q = p
6072     p(0) = p(0) - 0.01#
6073     p(1) = p(1) - 0.015#
6074     q(0) = q(0) + 0.01#
6075     q(1) = q(1) + 0.015#
6076     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6077     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6079     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6080     EndEntity
6081     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6082     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6083     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6085     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6087     doc.SketchManager.InsertSketch True
6088     Set feature = NewestFeature()
6089     Remember "0", feature
6090     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6093     doc.ClearSelection2 True
6094     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6096     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6098     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6099     Remember "1", feature
6100     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6103     doc.ClearSelection2 True
6104     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6106     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6107     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6108     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6116     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6119     doc.ClearSelection2 True
6120     StartSketch "XY", Nothing, 0.0#
6121     p = LocalPoint(0.0#, 0.0#, 0.0#)
6122     q = p
6123     p(0) = p(0) - 0.01#
6124     p(1) = p(1) - 0.015#
6125     q(0) = q(0) + 0.01#
6126     q(1) = q(1) + 0.015#
6127     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6128     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6130     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6131     EndEntity
6132     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6133     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6134     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6136     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6138     doc.SketchManager.InsertSketch True
6139     Set feature = NewestFeature()
6140     Remember "0", feature
6141     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6144     doc.ClearSelection2 True
6145     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6147     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6149     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6150     Remember "1", feature
6151     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6154     doc.ClearSelection2 True
6155     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6157     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6158     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6159     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6167     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6170     doc.ClearSelection2 True
6171     StartSketch "XY", Nothing, 0.0#
6172     p = LocalPoint(0.0#, 0.0#, 0.0#)
6173     q = p
6174     p(0) = p(0) - 0.01#
6175     p(1) = p(1) - 0.015#
6176     q(0) = q(0) + 0.01#
6177     q(1) = q(1) + 0.015#
6178     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6179     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6181     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6182     EndEntity
6183     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6184     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6185     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6187     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6189     doc.SketchManager.InsertSketch True
6190     Set feature = NewestFeature()
6191     Remember "0", feature
6192     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6195     doc.ClearSelection2 True
6196     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6198     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6200     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6201     Remember "1", feature
6202     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6205     doc.ClearSelection2 True
6206     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6207     If swMajor >= 34 Then
6208         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6210         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6213         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6215     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6216     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6224     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6227     doc.ClearSelection2 True
6228     StartSketch "XY", Nothing, 0.0#
6229     p = LocalPoint(0.0#, 0.0#, 0.0#)
6230     q = p
6231     p(0) = p(0) - 0.01#
6232     p(1) = p(1) - 0.015#
6233     q(0) = q(0) + 0.01#
6234     q(1) = q(1) + 0.015#
6235     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6236     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6238     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6239     EndEntity
6240     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6241     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6242     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6244     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6246     doc.SketchManager.InsertSketch True
6247     Set feature = NewestFeature()
6248     Remember "0", feature
6249     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6250     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6252     doc.ClearSelection2 True
6253     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6255     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6257     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6258     Remember "1", feature
6259     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6260     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6262     doc.ClearSelection2 True
6263     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6264     If swMajor >= 34 Then
6265         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6267         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6270         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6272     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6273     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6281     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6284     doc.ClearSelection2 True
6285     StartSketch "XY", Nothing, 0.0#
6286     p = LocalPoint(0.0#, 0.0#, 0.0#)
6287     q = p
6288     p(0) = p(0) - 0.01#
6289     p(1) = p(1) - 0.015#
6290     q(0) = q(0) + 0.01#
6291     q(1) = q(1) + 0.015#
6292     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6293     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6295     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6296     EndEntity
6297     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6298     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6299     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6301     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6303     doc.SketchManager.InsertSketch True
6304     Set feature = NewestFeature()
6305     Remember "0", feature
6306     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6309     doc.ClearSelection2 True
6310     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6312     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6314     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6315     Remember "1", feature
6316     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6319     doc.ClearSelection2 True
6320     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6321     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6322     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6330     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6333     doc.ClearSelection2 True
6334     StartSketch "XY", Nothing, 0.0#
6335     p = LocalPoint(0.0#, 0.0#, 0.0#)
6336     q = p
6337     p(0) = p(0) - 0.01#
6338     p(1) = p(1) - 0.015#
6339     q(0) = q(0) + 0.01#
6340     q(1) = q(1) + 0.015#
6341     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6342     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6344     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6345     EndEntity
6346     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6347     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6348     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6350     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6352     doc.SketchManager.InsertSketch True
6353     Set feature = NewestFeature()
6354     Remember "0", feature
6355     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6356     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6358     doc.ClearSelection2 True
6359     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6361     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6363     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6364     Remember "1", feature
6365     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6368     doc.ClearSelection2 True
6369     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6370     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6371     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6379     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6382     doc.ClearSelection2 True
6383     StartSketch "XY", Nothing, 0.0#
6384     p = LocalPoint(0.0#, 0.0#, 0.0#)
6385     q = p
6386     p(0) = p(0) - 0.01#
6387     p(1) = p(1) - 0.015#
6388     q(0) = q(0) + 0.01#
6389     q(1) = q(1) + 0.015#
6390     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6391     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6393     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6394     EndEntity
6395     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6396     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6397     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6399     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6401     doc.SketchManager.InsertSketch True
6402     Set feature = NewestFeature()
6403     Remember "0", feature
6404     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6407     doc.ClearSelection2 True
6408     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6410     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6412     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6413     Remember "1", feature
6414     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6415     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6417     doc.ClearSelection2 True
6418     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6420     doc.InsertFeatureShell 0.0015#, False
6421     Set feature = NewestFeature()
6422     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6424     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6425     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6433     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6436     doc.ClearSelection2 True
6437     StartSketch "XY", Nothing, 0.0#
6438     p = LocalPoint(0.0#, 0.0#, 0.0#)
6439     q = p
6440     p(0) = p(0) - 0.01#
6441     p(1) = p(1) - 0.015#
6442     q(0) = q(0) + 0.01#
6443     q(1) = q(1) + 0.015#
6444     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6445     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6447     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6448     EndEntity
6449     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6450     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6451     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6453     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6455     doc.SketchManager.InsertSketch True
6456     Set feature = NewestFeature()
6457     Remember "0", feature
6458     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6459     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6461     doc.ClearSelection2 True
6462     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6464     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6466     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6467     Remember "1", feature
6468     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6471     doc.ClearSelection2 True
6472     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6474     doc.InsertFeatureShell 0.002#, False
6475     Set feature = NewestFeature()
6476     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6478     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6479     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6490     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6491     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6493     doc.ClearSelection2 True
6494     StartSketch "XY", Nothing, 0.0#
6495     p = LocalPoint(0.0#, 0.0#, 0.0#)
6496     q = LocalPoint(0.06#, 0.04#, 0.0#)
6497     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6498     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6500     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6501     EndEntity
6502     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6503     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6504     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6506     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6508     doc.SketchManager.InsertSketch True
6509     Set feature = NewestFeature()
6510     Remember "0", feature
6511     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6512     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6514     doc.ClearSelection2 True
6515     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6517     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6519     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6520     Remember "1", feature
6521     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6524     doc.ClearSelection2 True
6525     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6526     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6528     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6529     Remember "hole", feature
6530     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6531     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6533     doc.ClearSelection2 True
6534     Set axis1 = WorldAxis(1, 0, 0)
6535     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6537     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6539     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6541     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6542     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6544     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6546     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6547     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6558     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6561     doc.ClearSelection2 True
6562     StartSketch "XY", Nothing, 0.0#
6563     p = LocalPoint(0.0#, 0.0#, 0.0#)
6564     q = LocalPoint(0.06#, 0.04#, 0.0#)
6565     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6566     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6568     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6569     EndEntity
6570     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6571     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6572     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6574     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6576     doc.SketchManager.InsertSketch True
6577     Set feature = NewestFeature()
6578     Remember "0", feature
6579     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6580     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6582     doc.ClearSelection2 True
6583     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6585     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6587     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6588     Remember "1", feature
6589     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6592     doc.ClearSelection2 True
6593     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6594     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6596     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6597     Remember "hole", feature
6598     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6601     doc.ClearSelection2 True
6602     Set axis1 = WorldAxis(1, 0, 0)
6603     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6605     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6607     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6609     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6610     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6612     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6614     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6615     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6624     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6627     doc.ClearSelection2 True
6628     StartSketch "XY", Nothing, 0.0#
6629     p = LocalPoint(0.0#, 0.0#, 0.0#)
6630     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6631     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6633     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6634     EndEntity
6635     Require segment, "Sketch entity creation failed"
6636     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6638     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6640     doc.SketchManager.InsertSketch True
6641     Set feature = NewestFeature()
6642     Remember "0", feature
6643     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6646     doc.ClearSelection2 True
6647     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6649     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6651     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6652     Remember "1", feature
6653     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6656     doc.ClearSelection2 True
6657     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6658     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6660     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6661     Remember "hole", feature
6662     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6665     doc.ClearSelection2 True
6666     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6668     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6670     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6671     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6673     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6675     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6676     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6685     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6688     doc.ClearSelection2 True
6689     StartSketch "XY", Nothing, 0.0#
6690     p = LocalPoint(0.0#, 0.0#, 0.0#)
6691     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6692     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6694     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6695     EndEntity
6696     Require segment, "Sketch entity creation failed"
6697     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6699     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6701     doc.SketchManager.InsertSketch True
6702     Set feature = NewestFeature()
6703     Remember "0", feature
6704     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6707     doc.ClearSelection2 True
6708     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6710     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6712     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6713     Remember "1", feature
6714     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6717     doc.ClearSelection2 True
6718     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6719     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6721     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6722     Remember "hole", feature
6723     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6726     doc.ClearSelection2 True
6727     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6729     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6731     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6732     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6734     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6736     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6737     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6745     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6748     doc.ClearSelection2 True
6749     StartSketch "XY", Nothing, 0.0#
6750     p = LocalPoint(0.0#, 0.0#, 0.0#)
6751     q = p
6752     p(0) = p(0) - 0.01#
6753     p(1) = p(1) - 0.015#
6754     q(0) = q(0) + 0.01#
6755     q(1) = q(1) + 0.015#
6756     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6757     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6759     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6760     EndEntity
6761     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6762     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6763     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6765     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6767     doc.SketchManager.InsertSketch True
6768     Set feature = NewestFeature()
6769     Remember "0", feature
6770     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6773     doc.ClearSelection2 True
6774     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6776     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6778     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6779     Remember "1", feature
6780     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6781     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6783     doc.ClearSelection2 True
6784     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6785     p = LocalPoint(0.0#, 0.015#, 0.005#)
6786     q = p
6787     p(0) = p(0) - 0.0025#
6788     p(1) = p(1) - 0.0025#
6789     q(0) = q(0) + 0.0025#
6790     q(1) = q(1) + 0.0025#
6791     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6792     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6794     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6795     EndEntity
6796     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6797     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6798     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6800     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6802     doc.SketchManager.InsertSketch True
6803     Set feature = NewestFeature()
6804     Remember "boss_profile", feature
6805     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6808     doc.ClearSelection2 True
6809     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6811     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6813     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6814     Remember "boss", feature
6815     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6818     doc.ClearSelection2 True
6819     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6821     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6823     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6824     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6826     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6828     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6829     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6837     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6838     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6840     doc.ClearSelection2 True
6841     StartSketch "XY", Nothing, 0.0#
6842     p = LocalPoint(0.0#, 0.0#, 0.0#)
6843     q = p
6844     p(0) = p(0) - 0.01#
6845     p(1) = p(1) - 0.015#
6846     q(0) = q(0) + 0.01#
6847     q(1) = q(1) + 0.015#
6848     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6849     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6851     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6852     EndEntity
6853     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6854     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6855     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6857     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6859     doc.SketchManager.InsertSketch True
6860     Set feature = NewestFeature()
6861     Remember "0", feature
6862     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6865     doc.ClearSelection2 True
6866     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6868     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6870     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6871     Remember "1", feature
6872     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6875     doc.ClearSelection2 True
6876     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6877     p = LocalPoint(0.0#, 0.015#, 0.005#)
6878     q = p
6879     p(0) = p(0) - 0.003#
6880     p(1) = p(1) - 0.0025#
6881     q(0) = q(0) + 0.003#
6882     q(1) = q(1) + 0.0025#
6883     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6884     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6886     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6887     EndEntity
6888     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6889     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6890     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6892     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6894     doc.SketchManager.InsertSketch True
6895     Set feature = NewestFeature()
6896     Remember "boss_profile", feature
6897     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6900     doc.ClearSelection2 True
6901     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6903     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6905     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6906     Remember "boss", feature
6907     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6910     doc.ClearSelection2 True
6911     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6913     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6915     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6916     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6918     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6920     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6921     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6930     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6933     doc.ClearSelection2 True
6934     StartSketch "XY", Nothing, 0.0#
6935     p = LocalPoint(0.0#, 0.0#, 0.0#)
6936     q = LocalPoint(0.03#, 0.0#, 0.0#)
6937     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6938     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6940     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6941     EndEntity
6942     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6944     segment.ConstructionGeometry = False
6945     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6946     p = LocalPoint(0.03#, 0.0#, 0.0#)
6947     q = LocalPoint(0.04#, 0.01#, 0.0#)
6948     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6949     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6950     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6952     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6953     EndEntity
6954     Require segment, "Sketch entity creation failed"
6955     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6956     p = LocalPoint(0.04#, 0.01#, 0.0#)
6957     q = LocalPoint(0.04#, 0.03#, 0.0#)
6958     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6959     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6961     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6962     EndEntity
6963     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6965     segment.ConstructionGeometry = False
6966     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6968     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6970     doc.SketchManager.InsertSketch True
6971     Set feature = NewestFeature()
6972     Remember "path", feature
6973     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6976     doc.ClearSelection2 True
6977     StartSketch "YZ", Nothing, 0.0#
6978     p = LocalPoint(0.0#, 0.0#, 0.0#)
6979     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6980     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6982     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6983     EndEntity
6984     Require segment, "Sketch entity creation failed"
6985     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6987     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6989     doc.SketchManager.InsertSketch True
6990     Set feature = NewestFeature()
6991     Remember "profile", feature
6992     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6993     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6995     doc.ClearSelection2 True
6996     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6998     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6999     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7001     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7003     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7004     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7013     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7014     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7016     doc.ClearSelection2 True
7017     StartSketch "XY", Nothing, 0.0#
7018     p = LocalPoint(0.0#, 0.0#, 0.0#)
7019     q = LocalPoint(0.03#, 0.0#, 0.0#)
7020     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7021     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7023     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7024     EndEntity
7025     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7027     segment.ConstructionGeometry = False
7028     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7029     p = LocalPoint(0.03#, 0.0#, 0.0#)
7030     q = LocalPoint(0.04#, 0.01#, 0.0#)
7031     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7032     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7033     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7035     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7036     EndEntity
7037     Require segment, "Sketch entity creation failed"
7038     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7039     p = LocalPoint(0.04#, 0.01#, 0.0#)
7040     q = LocalPoint(0.04#, 0.03#, 0.0#)
7041     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7042     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7044     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7045     EndEntity
7046     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7048     segment.ConstructionGeometry = False
7049     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7051     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7053     doc.SketchManager.InsertSketch True
7054     Set feature = NewestFeature()
7055     Remember "path", feature
7056     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7059     doc.ClearSelection2 True
7060     StartSketch "YZ", Nothing, 0.0#
7061     p = LocalPoint(0.0#, 0.0#, 0.0#)
7062     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7063     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7065     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7066     EndEntity
7067     Require segment, "Sketch entity creation failed"
7068     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7070     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7072     doc.SketchManager.InsertSketch True
7073     Set feature = NewestFeature()
7074     Remember "profile", feature
7075     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7076     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7078     doc.ClearSelection2 True
7079     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7081     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7082     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7084     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7086     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7087     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7096     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7099     doc.ClearSelection2 True
7100     StartSketch "XY", Nothing, 0.0#
7101     p = LocalPoint(0.0#, 0.0#, 0.0#)
7102     q = p
7103     p(0) = p(0) - 0.01#
7104     p(1) = p(1) - 0.01#
7105     q(0) = q(0) + 0.01#
7106     q(1) = q(1) + 0.01#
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
7120     Remember "bottom", feature
7121     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7124     doc.ClearSelection2 True
7125     StartSketch "XY", Nothing, 0.03#
7126     p = LocalPoint(0.0#, 0.0#, 0.03#)
7127     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7128     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7130     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7131     EndEntity
7132     Require segment, "Sketch entity creation failed"
7133     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7135     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7137     doc.SketchManager.InsertSketch True
7138     Set feature = NewestFeature()
7139     Remember "top", feature
7140     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7141     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7143     doc.ClearSelection2 True
7144     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7146     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7147     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7149     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7151     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7152     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7161     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7164     doc.ClearSelection2 True
7165     StartSketch "XY", Nothing, 0.0#
7166     p = LocalPoint(0.0#, 0.0#, 0.0#)
7167     q = p
7168     p(0) = p(0) - 0.01#
7169     p(1) = p(1) - 0.01#
7170     q(0) = q(0) + 0.01#
7171     q(1) = q(1) + 0.01#
7172     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7173     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7175     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7176     EndEntity
7177     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7178     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7179     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7181     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7183     doc.SketchManager.InsertSketch True
7184     Set feature = NewestFeature()
7185     Remember "bottom", feature
7186     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7187     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7189     doc.ClearSelection2 True
7190     StartSketch "XY", Nothing, 0.04#
7191     p = LocalPoint(0.0#, 0.0#, 0.04#)
7192     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7193     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7195     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7196     EndEntity
7197     Require segment, "Sketch entity creation failed"
7198     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7202     doc.SketchManager.InsertSketch True
7203     Set feature = NewestFeature()
7204     Remember "top", feature
7205     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7208     doc.ClearSelection2 True
7209     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7211     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7212     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7214     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7216     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7217     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7226     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7229     doc.ClearSelection2 True
7230     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7232     Set feature = doc.FirstFeature()
7233     Remember "0", feature
7234     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7237     doc.ClearSelection2 True
7238     StartSketch "XY", Nothing, 0.0#
7239     p = LocalPoint(0.0#, 0.0#, 0.0#)
7240     q = p
7241     p(0) = p(0) - 0.01#
7242     p(1) = p(1) - 0.015#
7243     q(0) = q(0) + 0.01#
7244     q(1) = q(1) + 0.015#
7245     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7246     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7248     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7249     EndEntity
7250     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7251     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7252     Set widthDimension = lastDimension
7253     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7255     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7257     doc.SketchManager.InsertSketch True
7258     Set feature = NewestFeature()
7259     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7260     Set widthDimension = Nothing
7261     Remember "1", feature
7262     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7265     doc.ClearSelection2 True
7266     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7268     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7270     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7271     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7273     Set display = feature.GetFirstDisplayDimension()
7274     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7276     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7277     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7286     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7289     doc.ClearSelection2 True
7290     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7292     Set feature = doc.FirstFeature()
7293     Remember "0", feature
7294     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7297     doc.ClearSelection2 True
7298     StartSketch "XY", Nothing, 0.0#
7299     p = LocalPoint(0.0#, 0.0#, 0.0#)
7300     q = p
7301     p(0) = p(0) - 0.0125#
7302     p(1) = p(1) - 0.015#
7303     q(0) = q(0) + 0.0125#
7304     q(1) = q(1) + 0.015#
7305     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7306     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7308     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7309     EndEntity
7310     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7311     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7312     Set widthDimension = lastDimension
7313     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7315     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7317     doc.SketchManager.InsertSketch True
7318     Set feature = NewestFeature()
7319     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7320     Set widthDimension = Nothing
7321     Remember "1", feature
7322     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7325     doc.ClearSelection2 True
7326     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7328     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7330     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7331     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7333     Set display = feature.GetFirstDisplayDimension()
7334     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7336     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7337     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7344     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7347     doc.ClearSelection2 True
7348     StartSketch "XY", Nothing, 0.015#
7349     p = LocalPoint(0.0#, 0.0#, 0.015#)
7350     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7351     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7353     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7354     EndEntity
7355     Require segment, "Sketch entity creation failed"
7356     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7358     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7360     doc.SketchManager.InsertSketch True
7361     Set feature = NewestFeature()
7362     Remember "0", feature
7363     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7366     doc.ClearSelection2 True
7367     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7369     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7371     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7372     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7379     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7382     doc.ClearSelection2 True
7383     StartSketch "XY", Nothing, 0.02#
7384     p = LocalPoint(0.0#, 0.0#, 0.02#)
7385     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7386     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7388     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7389     EndEntity
7390     Require segment, "Sketch entity creation failed"
7391     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7393     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7395     doc.SketchManager.InsertSketch True
7396     Set feature = NewestFeature()
7397     Remember "0", feature
7398     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7401     doc.ClearSelection2 True
7402     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7404     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7406     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7407     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7415     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7418     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7420     doc.SketchManager.Insert3DSketch True
7421     p = Array(0.0#, 0.0#, 0.0#)
7422     q = Array(0.02#, 0.0#, 0.0#)
7423     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7424     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7426     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7427     EndEntity
7428     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7430     segment.ConstructionGeometry = False
7431     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7432     p = Array(0.02#, 0.0#, 0.0#)
7433     q = Array(0.02#, 0.02#, 0.01#)
7434     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7435     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7437     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7438     EndEntity
7439     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7441     segment.ConstructionGeometry = False
7442     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7444     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7446     doc.SketchManager.Insert3DSketch True
7447     Set feature = NewestFeature()
7448     Remember "path", feature
7449     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7452     doc.ClearSelection2 True
7453     StartSketch "YZ", Nothing, 0.0#
7454     p = LocalPoint(0.0#, 0.0#, 0.0#)
7455     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7456     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7458     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7459     EndEntity
7460     Require segment, "Sketch entity creation failed"
7461     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7463     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7465     doc.SketchManager.InsertSketch True
7466     Set feature = NewestFeature()
7467     Remember "profile", feature
7468     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7471     doc.ClearSelection2 True
7472     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7474     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7475     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7477     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7479     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7480     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7488     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7491     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7493     doc.SketchManager.Insert3DSketch True
7494     p = Array(0.0#, 0.0#, 0.0#)
7495     q = Array(0.02#, 0.0#, 0.0#)
7496     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7497     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7499     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7500     EndEntity
7501     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7503     segment.ConstructionGeometry = False
7504     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7505     p = Array(0.02#, 0.0#, 0.0#)
7506     q = Array(0.02#, 0.02#, 0.015#)
7507     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7508     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7510     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7511     EndEntity
7512     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7514     segment.ConstructionGeometry = False
7515     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7517     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7519     doc.SketchManager.Insert3DSketch True
7520     Set feature = NewestFeature()
7521     Remember "path", feature
7522     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7523     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7525     doc.ClearSelection2 True
7526     StartSketch "YZ", Nothing, 0.0#
7527     p = LocalPoint(0.0#, 0.0#, 0.0#)
7528     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7529     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7531     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7532     EndEntity
7533     Require segment, "Sketch entity creation failed"
7534     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7536     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7538     doc.SketchManager.InsertSketch True
7539     Set feature = NewestFeature()
7540     Remember "profile", feature
7541     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7542     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7544     doc.ClearSelection2 True
7545     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7547     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7548     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7550     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7552     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7553     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7562     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7565     doc.ClearSelection2 True
7566     StartSketch "XY", Nothing, 0.0#
7567     p = LocalPoint(0.0#, 0.0#, 0.0#)
7568     q = p
7569     p(0) = p(0) - 0.01#
7570     p(1) = p(1) - 0.015#
7571     q(0) = q(0) + 0.01#
7572     q(1) = q(1) + 0.015#
7573     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7574     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7576     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7577     EndEntity
7578     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7579     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7580     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7582     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7584     doc.SketchManager.InsertSketch True
7585     Set feature = NewestFeature()
7586     Remember "0", feature
7587     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7590     doc.ClearSelection2 True
7591     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7593     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7595     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7596     Remember "1", feature
7597     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7600     doc.ClearSelection2 True
7601     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7603     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7605     doc.GraphicsRedraw2
7606     Set feature = lastFeature
7607     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7616     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7619     doc.ClearSelection2 True
7620     StartSketch "XY", Nothing, 0.0#
7621     p = LocalPoint(0.0#, 0.0#, 0.0#)
7622     q = p
7623     p(0) = p(0) - 0.01#
7624     p(1) = p(1) - 0.015#
7625     q(0) = q(0) + 0.01#
7626     q(1) = q(1) + 0.015#
7627     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7628     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7630     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7631     EndEntity
7632     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7633     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7634     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7636     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7638     doc.SketchManager.InsertSketch True
7639     Set feature = NewestFeature()
7640     Remember "0", feature
7641     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7644     doc.ClearSelection2 True
7645     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7647     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7649     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7650     Remember "1", feature
7651     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7652     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7654     doc.ClearSelection2 True
7655     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7657     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7659     doc.GraphicsRedraw2
7660     Set feature = lastFeature
7661     Remember "2", feature
7662     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7665     doc.ClearSelection2 True
7666     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7668     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7670     doc.GraphicsRedraw2
7671     Set feature = lastFeature
7672     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7679     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7682     doc.ClearSelection2 True
7683     StartSketch "XY", Nothing, 0.0#
7684     p = LocalPoint(0.0#, 0.0#, 0.0#)
7685     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7686     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7688     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7689     EndEntity
7690     Require segment, "Sketch entity creation failed"
7691     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7693     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7695     doc.SketchManager.InsertSketch True
7696     Set feature = NewestFeature()
7697     Remember "0", feature
7698     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7701     doc.ClearSelection2 True
7702     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7704     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7706     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7707     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7715     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7718     doc.ClearSelection2 True
7719     StartSketch "XY", Nothing, 0.0#
7720     p = LocalPoint(0.0#, 0.0#, 0.0#)
7721     q = LocalPoint(0.1#, 0.06#, 0.0#)
7722     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7723     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7725     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7726     EndEntity
7727     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7728     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7729     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7731     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7733     doc.SketchManager.InsertSketch True
7734     Set feature = NewestFeature()
7735     Remember "0", feature
7736     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7739     doc.ClearSelection2 True
7740     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7741     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7749     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7752     doc.ClearSelection2 True
7753     StartSketch "XY", Nothing, 0.0#
7754     p = LocalPoint(0.0#, 0.0#, 0.0#)
7755     q = LocalPoint(0.1#, 0.06#, 0.0#)
7756     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7757     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7759     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7760     EndEntity
7761     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7762     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7763     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7765     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7767     doc.SketchManager.InsertSketch True
7768     Set feature = NewestFeature()
7769     Remember "0", feature
7770     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7773     doc.ClearSelection2 True
7774     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7775     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7784     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7787     doc.ClearSelection2 True
7788     StartSketch "XY", Nothing, 0.0#
7789     p = LocalPoint(0.0#, 0.0#, 0.0#)
7790     q = LocalPoint(0.1#, 0.06#, 0.0#)
7791     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7792     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7794     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7795     EndEntity
7796     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7797     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7798     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7800     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7802     doc.SketchManager.InsertSketch True
7803     Set feature = NewestFeature()
7804     Remember "0", feature
7805     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7808     doc.ClearSelection2 True
7809     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7810     Remember "1", feature
7811     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7814     doc.ClearSelection2 True
7815     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7816     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7817     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7826     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7827     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7829     doc.ClearSelection2 True
7830     StartSketch "XY", Nothing, 0.0#
7831     p = LocalPoint(0.0#, 0.0#, 0.0#)
7832     q = LocalPoint(0.1#, 0.06#, 0.0#)
7833     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7834     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7836     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7837     EndEntity
7838     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7839     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7840     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7842     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7844     doc.SketchManager.InsertSketch True
7845     Set feature = NewestFeature()
7846     Remember "0", feature
7847     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7848     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7850     doc.ClearSelection2 True
7851     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7852     Remember "1", feature
7853     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7854     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7856     doc.ClearSelection2 True
7857     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7858     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7859     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7868     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7871     doc.ClearSelection2 True
7872     StartSketch "XY", Nothing, 0.0#
7873     p = LocalPoint(0.0#, 0.0#, 0.0#)
7874     q = LocalPoint(0.1#, 0.06#, 0.0#)
7875     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7876     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7878     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7879     EndEntity
7880     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7881     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7882     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7884     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7886     doc.SketchManager.InsertSketch True
7887     Set feature = NewestFeature()
7888     Remember "0", feature
7889     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7892     doc.ClearSelection2 True
7893     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7894     Remember "1", feature
7895     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7896     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7898     doc.ClearSelection2 True
7899     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7900     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7901     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7910     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7913     doc.ClearSelection2 True
7914     StartSketch "XY", Nothing, 0.0#
7915     p = LocalPoint(0.0#, 0.0#, 0.0#)
7916     q = LocalPoint(0.1#, 0.06#, 0.0#)
7917     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7918     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7920     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7921     EndEntity
7922     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7923     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7924     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7926     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7928     doc.SketchManager.InsertSketch True
7929     Set feature = NewestFeature()
7930     Remember "0", feature
7931     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7934     doc.ClearSelection2 True
7935     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7936     Remember "1", feature
7937     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7938     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7940     doc.ClearSelection2 True
7941     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7942     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7943     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7952     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7955     doc.ClearSelection2 True
7956     StartSketch "XY", Nothing, 0.0#
7957     p = LocalPoint(0.0#, 0.0#, 0.0#)
7958     q = LocalPoint(0.1#, 0.06#, 0.0#)
7959     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7960     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7962     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7963     EndEntity
7964     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7965     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7966     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7968     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7970     doc.SketchManager.InsertSketch True
7971     Set feature = NewestFeature()
7972     Remember "0", feature
7973     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7976     doc.ClearSelection2 True
7977     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7978     Remember "1", feature
7979     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7982     doc.ClearSelection2 True
7983     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7984     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7985     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7995     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7998     doc.ClearSelection2 True
7999     StartSketch "XY", Nothing, 0.0#
8000     p = LocalPoint(0.0#, 0.0#, 0.0#)
8001     q = LocalPoint(0.1#, 0.06#, 0.0#)
8002     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8003     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8005     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8006     EndEntity
8007     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8008     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8009     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8011     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8013     doc.SketchManager.InsertSketch True
8014     Set feature = NewestFeature()
8015     Remember "0", feature
8016     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8019     doc.ClearSelection2 True
8020     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8021     Remember "1", feature
8022     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8023     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8025     doc.ClearSelection2 True
8026     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8027     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8028     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8029     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8039     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8042     doc.ClearSelection2 True
8043     StartSketch "XY", Nothing, 0.0#
8044     p = LocalPoint(0.0#, 0.0#, 0.0#)
8045     q = LocalPoint(0.1#, 0.06#, 0.0#)
8046     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8047     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8049     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8050     EndEntity
8051     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8052     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8053     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8055     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8057     doc.SketchManager.InsertSketch True
8058     Set feature = NewestFeature()
8059     Remember "0", feature
8060     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8063     doc.ClearSelection2 True
8064     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8065     Remember "1", feature
8066     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8069     doc.ClearSelection2 True
8070     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8071     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8072     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8073     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8082     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8083     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8085     doc.ClearSelection2 True
8086     StartSketch "XY", Nothing, 0.0#
8087     p = LocalPoint(0.0#, 0.0#, 0.0#)
8088     q = LocalPoint(0.1#, 0.06#, 0.0#)
8089     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8090     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8092     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8093     EndEntity
8094     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8095     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8096     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8098     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8100     doc.SketchManager.InsertSketch True
8101     Set feature = NewestFeature()
8102     Remember "0", feature
8103     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8104     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8106     doc.ClearSelection2 True
8107     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8108     Remember "1", feature
8109     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8112     doc.ClearSelection2 True
8113     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8114     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8115     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8128     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8131     doc.ClearSelection2 True
8132     StartSketch "XY", Nothing, 0.0#
8133     p = LocalPoint(0.0#, 0.0#, 0.0#)
8134     q = LocalPoint(0.1#, 0.06#, 0.0#)
8135     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8136     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8138     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8139     EndEntity
8140     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8141     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8142     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8144     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8146     doc.SketchManager.InsertSketch True
8147     Set feature = NewestFeature()
8148     Remember "0", feature
8149     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8152     doc.ClearSelection2 True
8153     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8154     Remember "1", feature
8155     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8158     doc.ClearSelection2 True
8159     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8160     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8161     Set flangeEdges(0) = segment
8162     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8163     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8164     Set flangeEdges(1) = segment
8165     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8166     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8167     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8168     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8177     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8180     doc.ClearSelection2 True
8181     StartSketch "XY", Nothing, 0.0#
8182     p = LocalPoint(0.0#, 0.0#, 0.0#)
8183     q = LocalPoint(0.1#, 0.06#, 0.0#)
8184     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8185     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8187     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8188     EndEntity
8189     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8190     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8191     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8193     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8195     doc.SketchManager.InsertSketch True
8196     Set feature = NewestFeature()
8197     Remember "0", feature
8198     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8201     doc.ClearSelection2 True
8202     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8203     Remember "1", feature
8204     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8207     doc.ClearSelection2 True
8208     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8209     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8210     Set flangeEdges(0) = segment
8211     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8212     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8213     Set flangeEdges(1) = segment
8214     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8215     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8216     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8217     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8226     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8229     doc.ClearSelection2 True
8230     StartSketch "XY", Nothing, 0.0#
8231     p = LocalPoint(0.0#, 0.0#, 0.0#)
8232     q = LocalPoint(0.1#, 0.06#, 0.0#)
8233     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8234     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8236     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8237     EndEntity
8238     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8239     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8240     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8242     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8244     doc.SketchManager.InsertSketch True
8245     Set feature = NewestFeature()
8246     Remember "0", feature
8247     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8250     doc.ClearSelection2 True
8251     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8252     Remember "1", feature
8253     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8256     doc.ClearSelection2 True
8257     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8258     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8259     Set flangeEdges(0) = segment
8260     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8261     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8262     Set flangeEdges(1) = segment
8263     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8264     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8265     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8266     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8275     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8278     doc.ClearSelection2 True
8279     StartSketch "XY", Nothing, 0.0#
8280     p = LocalPoint(0.0#, 0.0#, 0.0#)
8281     q = LocalPoint(0.1#, 0.06#, 0.0#)
8282     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8283     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8285     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8286     EndEntity
8287     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8288     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8289     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8291     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8293     doc.SketchManager.InsertSketch True
8294     Set feature = NewestFeature()
8295     Remember "0", feature
8296     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8299     doc.ClearSelection2 True
8300     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8301     Remember "1", feature
8302     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8303     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8305     doc.ClearSelection2 True
8306     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8307     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8308     Set flangeEdges(0) = segment
8309     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8310     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8311     Set flangeEdges(1) = segment
8312     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8313     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8314     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8315     Remember "2", feature
End Sub

Private Sub Build53()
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
8351     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8354     doc.ClearSelection2 True
8355     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8356     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8357     Set flangeEdges(0) = segment
8358     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8359     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8360     Set flangeEdges(1) = segment
8361     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8362     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8363     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8364     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8373     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8376     doc.ClearSelection2 True
8377     StartSketch "XY", Nothing, 0.0#
8378     p = LocalPoint(0.0#, 0.0#, 0.0#)
8379     q = LocalPoint(0.1#, 0.06#, 0.0#)
8380     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8381     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8383     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8384     EndEntity
8385     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8386     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8387     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8389     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8391     doc.SketchManager.InsertSketch True
8392     Set feature = NewestFeature()
8393     Remember "0", feature
8394     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8397     doc.ClearSelection2 True
8398     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8399     Remember "1", feature
8400     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8403     doc.ClearSelection2 True
8404     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8405     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8406     Set flangeEdges(0) = segment
8407     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8408     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8409     Set flangeEdges(1) = segment
8410     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8411     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8412     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8413     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8422     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8425     doc.ClearSelection2 True
8426     StartSketch "XY", Nothing, 0.0#
8427     p = LocalPoint(0.0#, 0.0#, 0.0#)
8428     q = LocalPoint(0.1#, 0.06#, 0.0#)
8429     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8430     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8432     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8433     EndEntity
8434     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8435     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8436     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8438     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8440     doc.SketchManager.InsertSketch True
8441     Set feature = NewestFeature()
8442     Remember "0", feature
8443     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8444     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8446     doc.ClearSelection2 True
8447     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8448     Remember "1", feature
8449     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8452     doc.ClearSelection2 True
8453     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8454     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8455     Remember "2", feature
8456     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8459     doc.ClearSelection2 True
8460     p = Array(0.05#, 0.06#, 0.022#)
8461     p(2) = FlangeTop(p(2), 2, 1)
8462     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8463     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8472     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8475     doc.ClearSelection2 True
8476     StartSketch "XY", Nothing, 0.0#
8477     p = LocalPoint(0.0#, 0.0#, 0.0#)
8478     q = LocalPoint(0.1#, 0.06#, 0.0#)
8479     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8480     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8482     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8483     EndEntity
8484     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8485     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8486     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8488     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8490     doc.SketchManager.InsertSketch True
8491     Set feature = NewestFeature()
8492     Remember "0", feature
8493     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8496     doc.ClearSelection2 True
8497     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8498     Remember "1", feature
8499     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8502     doc.ClearSelection2 True
8503     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8504     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8505     Remember "2", feature
8506     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8509     doc.ClearSelection2 True
8510     p = Array(0.05#, 0.06#, 0.022#)
8511     p(2) = FlangeTop(p(2), 2, 1)
8512     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8513     Remember "3", feature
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
8561     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8564     doc.ClearSelection2 True
8565     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8566     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8567     Remember "2", feature
8568     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8571     doc.ClearSelection2 True
8572     p = Array(0.05#, 0.06#, 0.022#)
8573     p(2) = FlangeTop(p(2), 2, 1)
8574     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8575     Remember "3", feature
End Sub

Private Sub Build61()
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
8611     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8614     doc.ClearSelection2 True
8615     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8616     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8617     Remember "2", feature
8618     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8621     doc.ClearSelection2 True
8622     p = Array(0.05#, 0.06#, 0.022#)
8623     p(2) = FlangeTop(p(2), 2, 1)
8624     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8625     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8634     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8637     doc.ClearSelection2 True
8638     StartSketch "XY", Nothing, 0.0#
8639     p = LocalPoint(0.0#, 0.0#, 0.0#)
8640     q = LocalPoint(0.1#, 0.06#, 0.0#)
8641     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8642     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8644     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8645     EndEntity
8646     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8647     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8648     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8650     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8652     doc.SketchManager.InsertSketch True
8653     Set feature = NewestFeature()
8654     Remember "0", feature
8655     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8658     doc.ClearSelection2 True
8659     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8660     Remember "1", feature
8661     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8664     doc.ClearSelection2 True
8665     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8666     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8667     Set flangeEdges(0) = segment
8668     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8669     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8670     Set flangeEdges(1) = segment
8671     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8672     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8673     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8674     Remember "2", feature
8675     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8678     doc.ClearSelection2 True
8679     Set feature = FoldedFlatPattern()
8680     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8689     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8692     doc.ClearSelection2 True
8693     StartSketch "XY", Nothing, 0.0#
8694     p = LocalPoint(0.0#, 0.0#, 0.0#)
8695     q = LocalPoint(0.1#, 0.06#, 0.0#)
8696     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8697     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8699     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8700     EndEntity
8701     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8702     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8703     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8705     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8707     doc.SketchManager.InsertSketch True
8708     Set feature = NewestFeature()
8709     Remember "0", feature
8710     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8713     doc.ClearSelection2 True
8714     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8715     Remember "1", feature
8716     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8719     doc.ClearSelection2 True
8720     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8721     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8722     Remember "2", feature
End Sub

Private Sub Build64()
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
8758     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8761     doc.ClearSelection2 True
8762     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8763     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8764     Remember "2", feature
End Sub

Private Sub Build65()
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
8800     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8803     doc.ClearSelection2 True
8804     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8805     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8806     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8815     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8818     doc.ClearSelection2 True
8819     StartSketch "XY", Nothing, 0.0#
8820     p = LocalPoint(0.0#, 0.0#, 0.0#)
8821     q = LocalPoint(0.1#, 0.06#, 0.0#)
8822     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8823     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8825     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8826     EndEntity
8827     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8828     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8829     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8831     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8833     doc.SketchManager.InsertSketch True
8834     Set feature = NewestFeature()
8835     Remember "0", feature
8836     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8837     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8839     doc.ClearSelection2 True
8840     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8841     Remember "1", feature
8842     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8845     doc.ClearSelection2 True
8846     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8847     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8848     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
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
8883     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8886     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8888     doc.ClearSelection2 True
8889     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8890     Set feature = BreakCornerFeature(0.003#)
8891     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8899     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8902     doc.ClearSelection2 True
8903     StartSketch "XY", Nothing, 0.0#
8904     p = LocalPoint(0.0#, 0.0#, 0.0#)
8905     q = LocalPoint(0.1#, 0.06#, 0.0#)
8906     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8907     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8909     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8910     EndEntity
8911     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8912     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8913     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8915     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8917     doc.SketchManager.InsertSketch True
8918     Set feature = NewestFeature()
8919     Remember "0", feature
8920     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8923     doc.ClearSelection2 True
8924     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8925     Remember "1", feature
8926     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8927     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8929     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8931     doc.ClearSelection2 True
8932     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8933     Set feature = BreakCornerFeature(0.005#)
8934     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8942     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8945     doc.ClearSelection2 True
8946     StartSketch "XY", Nothing, 0.0#
8947     p = LocalPoint(0.0#, 0.0#, 0.0#)
8948     q = LocalPoint(0.1#, 0.06#, 0.0#)
8949     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8950     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8952     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8953     EndEntity
8954     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8955     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8956     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8958     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8960     doc.SketchManager.InsertSketch True
8961     Set feature = NewestFeature()
8962     Remember "0", feature
8963     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8966     doc.ClearSelection2 True
8967     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8968     Remember "1", feature
8969     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8972     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8974     doc.ClearSelection2 True
8975     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8976     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8977     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8978     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8979     Set feature = BreakCornerFeature(0.003#)
8980     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8989     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8992     doc.ClearSelection2 True
8993     StartSketch "XY", Nothing, 0.0#
8994     p = LocalPoint(0.0#, 0.0#, 0.0#)
8995     q = LocalPoint(0.1#, 0.06#, 0.0#)
8996     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8997     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8999     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9000     EndEntity
9001     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9002     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9003     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9005     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9007     doc.SketchManager.InsertSketch True
9008     Set feature = NewestFeature()
9009     Remember "0", feature
9010     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9013     doc.ClearSelection2 True
9014     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9015     Remember "1", feature
9016     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9019     doc.ClearSelection2 True
9020     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9021     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9023     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9024     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9035     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9038     doc.ClearSelection2 True
9039     StartSketch "XY", Nothing, 0.0#
9040     p = LocalPoint(0.0#, 0.0#, 0.0#)
9041     q = LocalPoint(0.1#, 0.06#, 0.0#)
9042     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9043     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9045     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9046     EndEntity
9047     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9048     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9049     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9051     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9053     doc.SketchManager.InsertSketch True
9054     Set feature = NewestFeature()
9055     Remember "0", feature
9056     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9059     doc.ClearSelection2 True
9060     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9061     Remember "1", feature
9062     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9065     doc.ClearSelection2 True
9066     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9067     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9069     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9070     Remember "hole", feature
9071     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9074     doc.ClearSelection2 True
9075     Set axis1 = WorldAxis(1, 0, 0)
9076     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9078     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9080     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9082     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9083     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9085     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9087     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9088     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9099     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9102     doc.ClearSelection2 True
9103     StartSketch "XY", Nothing, 0.0#
9104     p = LocalPoint(0.0#, 0.0#, 0.0#)
9105     q = LocalPoint(0.1#, 0.06#, 0.0#)
9106     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9107     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9109     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9110     EndEntity
9111     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9112     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9113     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9115     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9117     doc.SketchManager.InsertSketch True
9118     Set feature = NewestFeature()
9119     Remember "0", feature
9120     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9123     doc.ClearSelection2 True
9124     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9125     Remember "1", feature
9126     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9129     doc.ClearSelection2 True
9130     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9131     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9133     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9134     Remember "hole", feature
9135     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9138     doc.ClearSelection2 True
9139     Set axis1 = WorldAxis(1, 0, 0)
9140     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9142     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9144     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9146     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9147     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9149     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9151     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9152     Remember "pattern", feature
9153     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9156     doc.ClearSelection2 True
9157     Set feature = ReferencePlane("YZ", 0.05#)
9158     Remember "4", feature
9159     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9160     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9162     doc.ClearSelection2 True
9163     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9165     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9167     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9168     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9170     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9171     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9173     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9175     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9176     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
9214     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9215     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9217     doc.ClearSelection2 True
9218     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9219     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9221     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9222     Remember "hole", feature
9223     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9226     doc.ClearSelection2 True
9227     Set axis1 = WorldAxis(1, 0, 0)
9228     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9230     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9232     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9234     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9235     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9237     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9239     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9240     Remember "pattern", feature
9241     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9242     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9244     doc.ClearSelection2 True
9245     Set feature = ReferencePlane("YZ", 0.05#)
9246     Remember "4", feature
9247     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9250     doc.ClearSelection2 True
9251     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9253     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9255     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9256     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9258     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9259     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9261     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9263     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9264     Remember "5", feature
9265     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9268     doc.ClearSelection2 True
9269     Set feature = FoldedFlatPattern()
9270     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9276     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9277     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9279     doc.ClearSelection2 True
9280     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9281     Set feature = InsertComponent("P01a", "block", transform, True)
9282     Remember "0", feature
9283     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9286     doc.ClearSelection2 True
9287     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9288     Set feature = InsertComponent("P02a", "ring", transform, False)
9289     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9295     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9298     doc.ClearSelection2 True
9299     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9300     Set feature = InsertComponent("P01a", "block", transform, True)
9301     Remember "0", feature
9302     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9303     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9305     doc.ClearSelection2 True
9306     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9307     Set feature = InsertComponent("P02a", "ring", transform, False)
9308     Remember "1", feature
9309     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9312     doc.ClearSelection2 True
9313     Set feature = components("block")
9314     Ground feature, False
9315     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9321     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9324     doc.ClearSelection2 True
9325     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9326     Set feature = InsertComponent("P01a", "block", transform, True)
9327     Remember "0", feature
9328     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9329     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9331     doc.ClearSelection2 True
9332     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9333     Set feature = InsertComponent("P02a", "ring", transform, False)
9334     Remember "1", feature
9335     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9338     doc.ClearSelection2 True
9339     Set feature = components("ring")
9340     Ground feature, True
9341     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9347     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9350     doc.ClearSelection2 True
9351     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9352     Set feature = InsertComponent("P01a", "block", transform, True)
9353     Remember "0", feature
9354     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9357     doc.ClearSelection2 True
9358     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9359     Set feature = InsertComponent("P02a", "ring", transform, False)
9360     Remember "1", feature
9361     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9362     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9364     doc.ClearSelection2 True
9365     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9367     feature.Visible = 0
9368     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9374     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9375     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9377     doc.ClearSelection2 True
9378     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9379     Set feature = InsertComponent("P01a", "block", transform, True)
9380     Remember "0", feature
9381     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9384     doc.ClearSelection2 True
9385     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9386     Set feature = InsertComponent("P02a", "ring", transform, False)
9387     Remember "1", feature
9388     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9391     doc.ClearSelection2 True
9392     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9394     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9395     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9401     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9404     doc.ClearSelection2 True
9405     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9406     Set feature = InsertComponent("P01a", "block", transform, True)
9407     Remember "0", feature
9408     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9411     doc.ClearSelection2 True
9412     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9413     Set feature = InsertComponent("P02a", "ring", transform, False)
9414     Remember "1", feature
9415     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9418     doc.ClearSelection2 True
9419     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9421     doc.ClearSelection2 True
9422     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9423     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9424     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9425     Remember "2", feature
End Sub

Private Sub Build80()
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
9445     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9448     doc.ClearSelection2 True
9449     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9451     doc.ClearSelection2 True
9452     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9453     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9454     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9455     Remember "2", feature
End Sub

Private Sub Build81()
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
9475     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9478     doc.ClearSelection2 True
9479     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9481     doc.ClearSelection2 True
9482     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9483     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9484     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9485     Remember "2", feature
End Sub

Private Sub Build82()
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
9505     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9508     doc.ClearSelection2 True
9509     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9511     doc.ClearSelection2 True
9512     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9513     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9514     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9515     Remember "2", feature
End Sub

Private Sub Build83()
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
9535     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9538     doc.ClearSelection2 True
9539     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9541     doc.ClearSelection2 True
9542     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9543     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9544     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
9545     Remember "2", feature
End Sub

Private Sub Build84()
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
9565     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9568     doc.ClearSelection2 True
9569     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9571     doc.ClearSelection2 True
9572     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9573     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9574     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9575     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9581     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9584     doc.ClearSelection2 True
9585     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9586     Set feature = InsertComponent("P03a", "P03a", transform, True)
9587     Remember "0", feature
9588     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9591     doc.ClearSelection2 True
9592     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9593     Set feature = InsertComponent("P16a", "P16a", transform, False)
9594     Remember "1", feature
9595     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9598     doc.ClearSelection2 True
9599     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9601     doc.ClearSelection2 True
9602     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9603     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9604     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9605     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9607     doc.ClearSelection2 True
9608     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9609     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9610     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9611     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9617     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9620     doc.ClearSelection2 True
9621     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9622     Set feature = InsertComponent("P03a", "P03a", transform, True)
9623     Remember "0", feature
9624     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9627     doc.ClearSelection2 True
9628     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9629     Set feature = InsertComponent("P16a", "P16a", transform, False)
9630     Remember "1", feature
9631     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9634     doc.ClearSelection2 True
9635     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9637     doc.ClearSelection2 True
9638     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9639     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9640     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9641     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9643     doc.ClearSelection2 True
9644     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9645     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9646     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9647     Remember "2", feature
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
9659     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9662     doc.ClearSelection2 True
9663     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9664     Set feature = InsertComponent("P01a", "P01a", transform, True)
9665     Remember "0", feature
9666     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9667     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9669     doc.ClearSelection2 True
9670     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9671     Set feature = InsertComponent("P16a", "P16a", transform, False)
9672     Remember "1", feature
9673     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9676     doc.ClearSelection2 True
9677     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9678     tangentTry = 0
9679     tangentAlign = 1
9680     tangentLog = ""
9681     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9683         doc.ClearSelection2 True
9684         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9685         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9686         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9687         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9688         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9689         If tangentOk Then Exit Do
9690         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9691         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9693         doc.EditUndo2 1
9694         tangentAlign = 1 - tangentAlign
9695         tangentTry = tangentTry + 1
    Loop
9697     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9698     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9699     Remember "2", feature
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
9711     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9714     doc.ClearSelection2 True
9715     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9716     Set feature = InsertComponent("P01a", "P01a", transform, True)
9717     Remember "0", feature
9718     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9719     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9721     doc.ClearSelection2 True
9722     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9723     Set feature = InsertComponent("P16a", "P16a", transform, False)
9724     Remember "1", feature
9725     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9728     doc.ClearSelection2 True
9729     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9730     tangentTry = 0
9731     tangentAlign = 0
9732     tangentLog = ""
9733     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9735         doc.ClearSelection2 True
9736         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9737         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9738         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9739         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9740         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9741         If tangentOk Then Exit Do
9742         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9743         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9745         doc.EditUndo2 1
9746         tangentAlign = 1 - tangentAlign
9747         tangentTry = tangentTry + 1
    Loop
9749     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9750     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9751     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9760     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9763     doc.ClearSelection2 True
9764     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9765     Set feature = InsertComponent("P01a", "block", transform, True)
9766     Remember "0", feature
9767     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9768     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9770     doc.ClearSelection2 True
9771     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9772     Set feature = InsertComponent("P02a", "ring", transform, False)
9773     Remember "1", feature
9774     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9775     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9777     doc.ClearSelection2 True
9778     Set axis1 = WorldAxis(1, 0, 0)
9779     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9781     doc.ClearSelection2 True
9782     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9784     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9786     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9788     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9790     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9792     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9794     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9795     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9804     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9807     doc.ClearSelection2 True
9808     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9809     Set feature = InsertComponent("P01a", "block", transform, True)
9810     Remember "0", feature
9811     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9814     doc.ClearSelection2 True
9815     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9816     Set feature = InsertComponent("P02a", "ring", transform, False)
9817     Remember "1", feature
9818     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9821     doc.ClearSelection2 True
9822     Set axis1 = WorldAxis(1, 0, 0)
9823     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9825     doc.ClearSelection2 True
9826     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9828     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9830     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9832     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9834     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9836     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9838     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9839     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
9845     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9848     doc.ClearSelection2 True
9849     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9850     Set feature = InsertComponent("P01a", "block", transform, True)
9851     Remember "0", feature
9852     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9855     doc.ClearSelection2 True
9856     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9857     Set feature = InsertComponent("P02a", "ring", transform, False)
9858     Remember "1", feature
9859     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9862     doc.ClearSelection2 True
9863     AddConfigurationState "second", Array("ring"), "master"
9864     Set feature = lastFeature
9865     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9871     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9872     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9874     doc.ClearSelection2 True
9875     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9876     Set feature = InsertComponent("P01a", "block", transform, True)
9877     Remember "0", feature
9878     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9879     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9881     doc.ClearSelection2 True
9882     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9883     Set feature = InsertComponent("P02a", "ring", transform, False)
9884     Remember "1", feature
9885     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9888     doc.ClearSelection2 True
9889     AddConfigurationState "second", Array("ring"), "second"
9890     Set feature = lastFeature
9891     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
9897     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9900     doc.ClearSelection2 True
9901     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9902     Set feature = InsertComponent("P01a", "block", transform, True)
9903     Remember "0", feature
9904     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9907     doc.ClearSelection2 True
9908     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9909     Set feature = InsertComponent("P02a", "ring", transform, False)
9910     Remember "1", feature
9911     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9914     doc.ClearSelection2 True
9915     AddDisplayStateState "View1", Array("ring"), "Default"
9916     Set feature = lastFeature
9917     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9923     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9926     doc.ClearSelection2 True
9927     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9928     Set feature = InsertComponent("P01a", "block", transform, True)
9929     Remember "0", feature
9930     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9933     doc.ClearSelection2 True
9934     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9935     Set feature = InsertComponent("P02a", "ring", transform, False)
9936     Remember "1", feature
9937     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9938     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9940     doc.ClearSelection2 True
9941     AddDisplayStateState "View1", Array("ring"), "View1"
9942     Set feature = lastFeature
9943     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9950     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9951     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9953     doc.ClearSelection2 True
9954     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9955     Set feature = InsertComponent("P01a", "block", transform, True)
9956     Remember "0", feature
9957     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9960     doc.ClearSelection2 True
9961     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9962     Set feature = InsertComponent("P02a", "ring", transform, False)
9963     Remember "1", feature
9964     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9965     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9967     doc.ClearSelection2 True
9968     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9970     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9972     doc.GraphicsRedraw2
9973     Set feature = lastFeature
9974     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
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
9995     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9998     doc.ClearSelection2 True
9999     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10001     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10003     doc.GraphicsRedraw2
10004     Set feature = lastFeature
10005     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10012     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10015     doc.ClearSelection2 True
10016     StartSketch "XZ", Nothing, 0.0#
10017     p = LocalPoint(0.0#, 0.0#, 0.0#)
10018     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10019     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10021     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10022     EndEntity
10023     Require segment, "Sketch entity creation failed"
10024     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10026     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10028     doc.SketchManager.InsertSketch True
10029     Set feature = NewestFeature()
10030     Remember "axis_circle", feature
10031     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10032     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10034     doc.ClearSelection2 True
10035     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10036     Remember "curve", feature
10037     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10040     doc.ClearSelection2 True
10041     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10042     Remember "profile_plane", feature
10043     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10046     doc.ClearSelection2 True
10047     StartSketchOnFeature Ref("profile_plane")
10048     VerifyProfilePlane
10049     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10050     ProfileCentre p
10051     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10052     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10054     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10055     EndEntity
10056     Require segment, "Sketch entity creation failed"
10057     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10058     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10060     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10062     doc.SketchManager.InsertSketch True
10063     Set feature = NewestFeature()
10064     Remember "profile", feature
10065     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10066     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10068     doc.ClearSelection2 True
10069     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10071     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10072     Set feature = Ref("curve")
10073     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10075     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10076     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10083     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10084     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10086     doc.ClearSelection2 True
10087     StartSketch "XZ", Nothing, 0.0#
10088     p = LocalPoint(0.0#, 0.0#, 0.0#)
10089     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10090     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10092     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10093     EndEntity
10094     Require segment, "Sketch entity creation failed"
10095     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10097     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10099     doc.SketchManager.InsertSketch True
10100     Set feature = NewestFeature()
10101     Remember "axis_circle", feature
10102     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10105     doc.ClearSelection2 True
10106     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10107     Remember "curve", feature
10108     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10109     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10111     doc.ClearSelection2 True
10112     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10113     Remember "profile_plane", feature
10114     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10117     doc.ClearSelection2 True
10118     StartSketchOnFeature Ref("profile_plane")
10119     VerifyProfilePlane
10120     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10121     ProfileCentre p
10122     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10123     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10125     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10126     EndEntity
10127     Require segment, "Sketch entity creation failed"
10128     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10129     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10131     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10133     doc.SketchManager.InsertSketch True
10134     Set feature = NewestFeature()
10135     Remember "profile", feature
10136     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10139     doc.ClearSelection2 True
10140     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10142     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10143     Set feature = Ref("curve")
10144     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10146     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10147     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10154     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10157     doc.ClearSelection2 True
10158     StartSketch "XZ", Nothing, 0.0#
10159     p = LocalPoint(0.0#, 0.0#, 0.0#)
10160     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10161     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10163     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10164     EndEntity
10165     Require segment, "Sketch entity creation failed"
10166     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10168     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10170     doc.SketchManager.InsertSketch True
10171     Set feature = NewestFeature()
10172     Remember "axis_circle", feature
10173     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10176     doc.ClearSelection2 True
10177     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10178     Remember "curve", feature
10179     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10182     doc.ClearSelection2 True
10183     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10184     Remember "profile_plane", feature
10185     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10188     doc.ClearSelection2 True
10189     StartSketchOnFeature Ref("profile_plane")
10190     VerifyProfilePlane
10191     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10192     ProfileCentre p
10193     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10194     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10196     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10197     EndEntity
10198     Require segment, "Sketch entity creation failed"
10199     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10200     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10202     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10204     doc.SketchManager.InsertSketch True
10205     Set feature = NewestFeature()
10206     Remember "profile", feature
10207     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10208     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10210     doc.ClearSelection2 True
10211     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10213     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10214     Set feature = Ref("curve")
10215     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10217     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10218     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10225     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10228     doc.ClearSelection2 True
10229     StartSketch "XZ", Nothing, 0.0#
10230     p = LocalPoint(0.0#, 0.0#, 0.0#)
10231     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10232     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10234     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10235     EndEntity
10236     Require segment, "Sketch entity creation failed"
10237     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10239     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10241     doc.SketchManager.InsertSketch True
10242     Set feature = NewestFeature()
10243     Remember "axis_circle", feature
10244     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10247     doc.ClearSelection2 True
10248     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10249     Remember "curve", feature
10250     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10251     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10253     doc.ClearSelection2 True
10254     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10255     Remember "profile_plane", feature
10256     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10259     doc.ClearSelection2 True
10260     StartSketchOnFeature Ref("profile_plane")
10261     VerifyProfilePlane
10262     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10263     ProfileCentre p
10264     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10265     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10267     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10268     EndEntity
10269     Require segment, "Sketch entity creation failed"
10270     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10271     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10273     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10275     doc.SketchManager.InsertSketch True
10276     Set feature = NewestFeature()
10277     Remember "profile", feature
10278     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10281     doc.ClearSelection2 True
10282     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10284     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10285     Set feature = Ref("curve")
10286     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10288     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10289     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10296     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10299     doc.ClearSelection2 True
10300     StartSketch "XZ", Nothing, 0.0#
10301     p = LocalPoint(0.0#, 0.0#, 0.0#)
10302     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10303     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10305     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10306     EndEntity
10307     Require segment, "Sketch entity creation failed"
10308     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10310     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10312     doc.SketchManager.InsertSketch True
10313     Set feature = NewestFeature()
10314     Remember "axis_circle", feature
10315     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10318     doc.ClearSelection2 True
10319     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10320     Remember "curve", feature
10321     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10324     doc.ClearSelection2 True
10325     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10326     Remember "profile_plane", feature
10327     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10330     doc.ClearSelection2 True
10331     StartSketchOnFeature Ref("profile_plane")
10332     VerifyProfilePlane
10333     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10334     ProfileCentre p
10335     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10336     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10338     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10339     EndEntity
10340     Require segment, "Sketch entity creation failed"
10341     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10342     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10344     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10346     doc.SketchManager.InsertSketch True
10347     Set feature = NewestFeature()
10348     Remember "profile", feature
10349     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10352     doc.ClearSelection2 True
10353     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10355     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10356     Set feature = Ref("curve")
10357     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10359     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10360     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10367     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10368     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10370     doc.ClearSelection2 True
10371     StartSketch "XZ", Nothing, 0.0#
10372     p = LocalPoint(0.0#, 0.0#, 0.0#)
10373     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10374     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10376     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10377     EndEntity
10378     Require segment, "Sketch entity creation failed"
10379     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10381     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10383     doc.SketchManager.InsertSketch True
10384     Set feature = NewestFeature()
10385     Remember "axis_circle", feature
10386     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10389     doc.ClearSelection2 True
10390     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10391     Remember "curve", feature
10392     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10395     doc.ClearSelection2 True
10396     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10397     Remember "profile_plane", feature
10398     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10401     doc.ClearSelection2 True
10402     StartSketchOnFeature Ref("profile_plane")
10403     VerifyProfilePlane
10404     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10405     ProfileCentre p
10406     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10407     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10409     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10410     EndEntity
10411     Require segment, "Sketch entity creation failed"
10412     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10413     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10415     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10417     doc.SketchManager.InsertSketch True
10418     Set feature = NewestFeature()
10419     Remember "profile", feature
10420     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10421     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10423     doc.ClearSelection2 True
10424     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10426     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10427     Set feature = Ref("curve")
10428     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10430     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10431     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10438     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10441     doc.ClearSelection2 True
10442     StartSketch "XZ", Nothing, 0.0#
10443     p = LocalPoint(0.0#, 0.0#, 0.0#)
10444     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10445     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10447     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10448     EndEntity
10449     Require segment, "Sketch entity creation failed"
10450     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10452     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10454     doc.SketchManager.InsertSketch True
10455     Set feature = NewestFeature()
10456     Remember "axis_circle", feature
10457     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10458     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10460     doc.ClearSelection2 True
10461     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10462     Remember "curve", feature
10463     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10466     doc.ClearSelection2 True
10467     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10468     Remember "profile_plane", feature
10469     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10472     doc.ClearSelection2 True
10473     StartSketchOnFeature Ref("profile_plane")
10474     VerifyProfilePlane
10475     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10476     ProfileCentre p
10477     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10478     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10480     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10481     EndEntity
10482     Require segment, "Sketch entity creation failed"
10483     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10484     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10486     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10488     doc.SketchManager.InsertSketch True
10489     Set feature = NewestFeature()
10490     Remember "profile", feature
10491     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10494     doc.ClearSelection2 True
10495     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10497     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10498     Set feature = Ref("curve")
10499     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10501     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10502     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10509     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10512     doc.ClearSelection2 True
10513     StartSketch "XZ", Nothing, 0.0#
10514     p = LocalPoint(0.0#, 0.0#, 0.0#)
10515     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10516     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10518     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10519     EndEntity
10520     Require segment, "Sketch entity creation failed"
10521     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10523     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10525     doc.SketchManager.InsertSketch True
10526     Set feature = NewestFeature()
10527     Remember "axis_circle", feature
10528     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10531     doc.ClearSelection2 True
10532     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10533     Remember "curve", feature
10534     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10537     doc.ClearSelection2 True
10538     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10539     Remember "profile_plane", feature
10540     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10543     doc.ClearSelection2 True
10544     StartSketchOnFeature Ref("profile_plane")
10545     VerifyProfilePlane
10546     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10547     ProfileCentre p
10548     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10549     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10551     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10552     EndEntity
10553     Require segment, "Sketch entity creation failed"
10554     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10555     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10557     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10559     doc.SketchManager.InsertSketch True
10560     Set feature = NewestFeature()
10561     Remember "profile", feature
10562     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10565     doc.ClearSelection2 True
10566     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10568     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10569     Set feature = Ref("curve")
10570     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10572     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10573     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10582     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10585     doc.ClearSelection2 True
10586     StartSketch "XZ", Nothing, 0.0#
10587     p = LocalPoint(0.0#, 0.0#, 0.0#)
10588     q = LocalPoint(0.04#, 0.0#, 0.0#)
10589     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10590     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10592     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10593     EndEntity
10594     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10596     segment.ConstructionGeometry = False
10597     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10598     p = LocalPoint(0.04#, 0.0#, 0.0#)
10599     q = LocalPoint(0.04#, 0.0#, 0.005#)
10600     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10601     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10603     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10604     EndEntity
10605     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10607     segment.ConstructionGeometry = False
10608     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10609     p = LocalPoint(0.04#, 0.0#, 0.005#)
10610     q = LocalPoint(0.005#, 0.0#, 0.005#)
10611     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10612     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10614     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10615     EndEntity
10616     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10618     segment.ConstructionGeometry = False
10619     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10620     p = LocalPoint(0.005#, 0.0#, 0.005#)
10621     q = LocalPoint(0.005#, 0.0#, 0.03#)
10622     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10623     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10625     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10626     EndEntity
10627     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10629     segment.ConstructionGeometry = False
10630     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10631     p = LocalPoint(0.005#, 0.0#, 0.03#)
10632     q = LocalPoint(0.0#, 0.0#, 0.03#)
10633     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10634     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10636     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10637     EndEntity
10638     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10640     segment.ConstructionGeometry = False
10641     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10642     p = LocalPoint(0.0#, 0.0#, 0.03#)
10643     q = LocalPoint(0.0#, 0.0#, 0.0#)
10644     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10645     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10647     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10648     EndEntity
10649     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10651     segment.ConstructionGeometry = False
10652     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10656     doc.SketchManager.InsertSketch True
10657     Set feature = NewestFeature()
10658     Remember "0", feature
10659     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10662     doc.ClearSelection2 True
10663     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10665     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10667     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10668     Remember "1", feature
10669     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10672     doc.ClearSelection2 True
10673     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10674     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10676     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10677     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10682     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10685     doc.ClearSelection2 True
10686     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10687     Set feature = doc
10688     Remember "0", feature
End Sub
