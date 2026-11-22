Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.22.9 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.22.9"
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
3729     If Left$(chosen, 17) = "modify-definition" Then
3730         Set BuildVariableHelix = ModifiedHelix(sketchFeature, reverse, clockwise, startAngle, regions, label, chosen)
3731         Exit Function
    End If
3733     If Not IsVariableCandidate(chosen) Then chosen = "height-pitch-cumulative-height"
3734     byHeight = (Left$(chosen, 12) = "height-pitch")
3735     If byHeight Then defined = swHelixDefinedBy_HeightAndPitch Else defined = swHelixDefinedBy_PitchAndRevolution
    stepLabel = currentIdentity & ": ClearSelection2"
3737     doc.ClearSelection2 True
3738     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3739     beforeName = NewestName()
3740     If IsVariableCandidate(probeCandidate) Then probeNote = chosen & ": Helixdef " & CStr(defined) & ", region argument " & IIf(byHeight, "cumulative height", "revolutions")
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3742     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3744     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3745     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3746         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3747         If byHeight Then argument = total Else argument = regions(3 * i)
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3749         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(argument, regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3752     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3753     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3754     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
3755     Set BuildVariableHelix = made
End Function

Private Function ModifiedHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String, ByVal chosen As String) As Object
    ' Round 11: a constant helix (InsertHelix), then IHelixFeatureData.VariablePitch = True and the regions set by SetRegionParameterAtIndex
    ' (Revolution, Pitch, Diameter; the -height candidate sets Height, the cumulative height, instead of Revolution), InsertRecord /
    ' AddLastRecord for a missing record, IFeature.ModifyDefinition. regions = Array(revolutions, pitch, diameter, ...) per region, metres.
    Dim beforeName As String, made As Object, helixData As Object, shown As Object, i As Long, count As Long, regionCount As Long, byHeight As Boolean
    Dim total As Double, notes As String, status As Long, added As Boolean, modified As Boolean, heights() As Double, lastRevolutions As Double
3764     regionCount = (UBound(regions) + 1) \ 3
3765     lastRevolutions = regions(3 * (regionCount - 1))
3766     byHeight = (Right$(chosen, 7) = "-height")
3767     ReDim heights(regionCount - 1)
3768     For i = 1 To regionCount - 1
3769         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3770         heights(i) = total
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
3773     doc.ClearSelection2 True
3774     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3775     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3777     doc.InsertHelix reverse, clockwise, False, False, swHelixDefinedBy_PitchAndRevolution, regions(1) * lastRevolutions, regions(1), lastRevolutions, 0#, startAngle
3778     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
    stepLabel = currentIdentity & ": GetDefinition"
3780     Set helixData = made.GetDefinition()
3781     Require helixData, "The helix definition is unavailable (IFeature.GetDefinition returned nothing)"
    stepLabel = currentIdentity & ": VariablePitch"
3783     helixData.VariablePitch = True
    stepLabel = currentIdentity & ": PitchCount"
3785     notes = "PitchCount after VariablePitch=True is " & CStr(helixData.PitchCount)
3786     For i = 0 To regionCount - 1
    stepLabel = currentIdentity & ": PitchCount"
3788         If i >= helixData.PitchCount Then
    stepLabel = currentIdentity & ": InsertRecord"
3790             added = helixData.InsertRecord(i)
3791             If added Then
3792                 notes = notes & "; record " & CStr(i) & " added by InsertRecord"
            Else
    stepLabel = currentIdentity & ": AddLastRecord"
3795                 added = helixData.AddLastRecord(Array(regions(3 * i), regions(3 * i + 1), heights(i), regions(3 * i + 2)))
3796                 notes = notes & "; record " & CStr(i) & " added by AddLastRecord: " & YesNo(added)
            End If
        End If
3799         If byHeight Then
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3801             status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Height, heights(i))
        Else
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3804             status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Revolution, regions(3 * i))
        End If
3806         If status <> 0 Then notes = notes & "; SetRegionParameterAtIndex(" & CStr(i) & ", region parameter) returned " & CStr(status)
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3808         status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Pitch, regions(3 * i + 1))
3809         If status <> 0 Then notes = notes & "; SetRegionParameterAtIndex(" & CStr(i) & ", pitch) returned " & CStr(status)
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3811         status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Diameter, regions(3 * i + 2))
3812         If status <> 0 Then notes = notes & "; SetRegionParameterAtIndex(" & CStr(i) & ", diameter) returned " & CStr(status)
    Next i
    stepLabel = currentIdentity & ": ModifyDefinition"
3815     modified = made.ModifyDefinition(helixData, doc, Nothing)
3816     notes = notes & "; ModifyDefinition returned " & YesNo(modified)
3817     probeNote = chosen & ": " & notes
3818     AppendLog currentFolder, currentIdentity, "helix", 0, 0, chosen & ": " & notes
    stepLabel = currentIdentity & ": GetDefinition"
3820     Set shown = made.GetDefinition()
3821     Require shown, "The helix definition is unavailable after ModifyDefinition"
    stepLabel = currentIdentity & ": PitchCount"
3823     count = shown.PitchCount
3824     On Error Resume Next
3825     For i = 0 To count - 1
    stepLabel = currentIdentity & ": GetRegionParameterAtIndex"
3827         AppendLog currentFolder, currentIdentity, "helix region", 0, 0, "region " & CStr(i) & ": revolution " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Revolution))) & _
            ", pitch " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Pitch) * 1000#)) & " mm, height " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Height) * 1000#)) & _
            " mm, diameter " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Diameter) * 1000#)) & " mm"
3830         Err.Clear
    Next i
3832     On Error GoTo 0
3833     HelixReadBack made, Array(-1#, -1#, -1#), label, True, regionCount
3834     Set ModifiedHelix = made
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3839     IsVariableCandidate = (itemName = "modify-definition-revolution" Or itemName = "modify-definition-height" Or itemName = "height-pitch-cumulative-height" Or itemName = "revolution-pitch-revolutions")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3848     Set reference = curveFeature.GetSpecificFeature2()
3849     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3851     Set firstEdge = reference.GetFirstSegment()
3852     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3854     Set curveObject = firstEdge.GetCurve()
3855     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3857     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3859     values = curveObject.Evaluate2(startParameter, 1)
3860     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3861     first = LBound(values)
3862     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3863     For i = 0 To 2
3864         helixStart(i) = CDbl(values(first + i))
3865         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3867     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3868     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3869     For i = 0 To 2
3870         helixTangent(i) = helixTangent(i) / length
    Next i
3872     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3879     Set reference = curveFeature.GetSpecificFeature2()
3880     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3882     Set edge = reference.GetFirstSegment()
3883     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
3884     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
3886         count = reference.GetSegmentCount()
3887         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
3889             Set edge = reference.GetNextSegment()
3890             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
3893     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
3900     helixEndKnown = False
3901     On Error GoTo Unavailable
3902     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
3904     Set curveObject = lastEdge.GetCurve()
3905     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3907     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3909     values = curveObject.Evaluate2(endParameter, 1)
3910     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
3911     first = LBound(values)
3912     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
3913     For i = 0 To 2
3914         helixEnd(i) = CDbl(values(first + i))
3915         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
3917     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
3918     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
3919     For i = 0 To 2
3920         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
3922     helixEndKnown = True
3923     Exit Sub
Unavailable:
3925     helixEndKnown = False
3926     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
3933     Set edge = CurveEdge(curveFeature, wantEnd)
3934     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
3936         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
3939         Set vertex = edge.GetStartVertex()
    End If
3941     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3943     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3945     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3947     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3949     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3951     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
3952     If wantEnd Then
3953         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
3955         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
3963     If IsPlaneCandidate(probeCandidate) And InStr(probeCandidate, "+") > 0 Then mode = Mid$(probeCandidate, InStr(probeCandidate, "+") + 1)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3965     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
3966     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3968         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3970         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
3971         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3974         Set reference = curveFeature.GetSpecificFeature2()
3975         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
3977         count = reference.GetSegmentCount()
3978         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
3980         Set edge = reference.GetFirstSegment()
3981         For i = 1 To count
3982             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3984             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3986             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3988             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
3990             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3993         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
3994         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
3996         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
4001     IsPlaneCandidate = (itemName = "edge-start-vertex" Or itemName = "edge-start-vertex+path-segments" Or itemName = "edge-start-vertex+path-by-name" Or itemName = "curve-start-vertex" Or itemName = "edge-end-vertex" Or itemName = "origin-on-curve")
End Function

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4008     doc.SketchManager.Insert3DSketch True
4009     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
4010     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
4012     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
4013     EndEntity
4014     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4016     doc.SketchManager.Insert3DSketch True
4017     Set sketchFeature = NewestFeature()
4018     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4020     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
4022     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4024     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
4026     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
4034     CurveStart curveFeature
4035     note = ""
4036     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
4037     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
4039     CurveEnd curveFeature
4040     chosen = probeCandidate
4041     If InStr(chosen, "+") > 0 Then chosen = Left$(chosen, InStr(chosen, "+") - 1)
4042     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
4044     doc.ClearSelection2 True
4045     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
4046     first = swRefPlaneReferenceConstraint_Perpendicular
4047     second = swRefPlaneReferenceConstraint_Coincident
4048     If chosen = "origin-on-curve" Then
4049         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
4050         second = 0
4051         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
4053         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
4055         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
4057         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4059     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4060     If IsPlaneCandidate(probeCandidate) Then probeNote = probeCandidate & ": " & how
4061     summary = SelectionSummary()
4062     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4064     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4065     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4066     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4071     If helixStartKnown Then
4072         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4074         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long
4082     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4084     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4085     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4086     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4087     first = LBound(matrix)
4088     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4089     If dotValue > 1# Then dotValue = 1#
4090     If dotValue < 0.000000000001 Then
4091         angle = 1.5707963267949
    Else
4093         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4095     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4097     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4100         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4101         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4102         If dotValue > 1# Then dotValue = 1#
4103         If dotValue < 0.000000000001 Then
4104             farAngle = 1.5707963267949
        Else
4106             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4108         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4110         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4111             RecordMitigation "profile-plane-through-curve-end", True, True
4112             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4113             For i = 0 To 2
4114                 helixStart(i) = helixEnd(i)
4115                 helixTangent(i) = helixEndTangent(i)
            Next i
4117             localValues = farValues
4118             angle = farAngle
4119             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4122     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4123     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4129     doc.ClearSelection2 True
4130     sketchPlane = "on_plane"
4131     Require planeFeature, "Profile plane was not built"
4132     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4134     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4136     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4141     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4142     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4143     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4150     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4152     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4154     Set centrePoint = circleSegment.GetCenterPoint2()
4155     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4157     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4159     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4161     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4163     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4165     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4166     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4168     doc.SketchAddConstraints "sgATPIERCE"
4169     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4170     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4172     doc.ClearSelection2 True
4173     Exit Sub
Skipped:
4175     reason = Err.Description
4176     On Error Resume Next
4177     RecordMitigation "pierce-relation-skipped", True, True
4178     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4179     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4181     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4185     Select Case index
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
4297     Select Case index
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
4409     Select Case index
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
4421     Select Case index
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
4533     checkFailures = ""
4534     checkReport = ""
4535     Select Case index
        Case 0
4537             ExpectVolume 6000.0#
4538             ExpectBound 0, -1, -10.0#
4539             ExpectBound 1, -1, -15.0#
4540             ExpectBound 2, -1, 0.0#
4541             ExpectBound 0, 1, 10.0#
4542             ExpectBound 1, 1, 15.0#
4543             ExpectBound 2, 1, 10.0#
        Case 1
4545             ExpectVolume 7200.0#
4546             ExpectBound 0, -1, -10.0#
4547             ExpectBound 1, -1, -15.0#
4548             ExpectBound 2, -1, 0.0#
4549             ExpectBound 0, 1, 10.0#
4550             ExpectBound 1, 1, 15.0#
4551             ExpectBound 2, 1, 12.0#
        Case 2
4553             ExpectVolume 62831.85#
4554             ExpectBound 0, -1, -30.0#
4555             ExpectBound 1, -1, -30.0#
4556             ExpectBound 2, -1, 0.0#
4557             ExpectBound 0, 1, 30.0#
4558             ExpectBound 1, 1, 30.0#
4559             ExpectBound 2, 1, 40.0#
        Case 3
4561             ExpectVolume 47123.89#
4562             ExpectBound 2, -1, 0.0#
4563             ExpectBound 2, 1, 40.0#
        Case 4
4565             ExpectVolume 5803.65#
4566             ExpectBound 0, -1, -10.0#
4567             ExpectBound 1, -1, -15.0#
4568             ExpectBound 2, -1, 0.0#
4569             ExpectBound 0, 1, 10.0#
4570             ExpectBound 1, 1, 15.0#
4571             ExpectBound 2, 1, 10.0#
        Case 5
4573             ExpectVolume 5671.7#
4574             ExpectBound 0, -1, -10.0#
4575             ExpectBound 1, -1, -15.0#
4576             ExpectBound 2, -1, 0.0#
4577             ExpectBound 0, 1, 10.0#
4578             ExpectBound 1, 1, 15.0#
4579             ExpectBound 2, 1, 10.0#
        Case 6
4581             ExpectVolume 5991.42#
4582             ExpectBound 0, -1, -10.0#
4583             ExpectBound 1, -1, -15.0#
4584             ExpectBound 2, -1, 0.0#
4585             ExpectBound 0, 1, 10.0#
4586             ExpectBound 1, 1, 15.0#
4587             ExpectBound 2, 1, 10.0#
        Case 7
4589             ExpectVolume 5980.69#
4590             ExpectBound 0, -1, -10.0#
4591             ExpectBound 1, -1, -15.0#
4592             ExpectBound 2, -1, 0.0#
4593             ExpectBound 0, 1, 10.0#
4594             ExpectBound 1, 1, 15.0#
4595             ExpectBound 2, 1, 10.0#
        Case 8
4597             ExpectVolume 5982.83#
4598             ExpectBound 0, -1, -10.0#
4599             ExpectBound 1, -1, -15.0#
4600             ExpectBound 2, -1, 0.0#
4601             ExpectBound 0, 1, 10.0#
4602             ExpectBound 1, 1, 15.0#
4603             ExpectBound 2, 1, 10.0#
        Case 9
4605             ExpectBound 0, -1, -10.0#
4606             ExpectBound 1, -1, -15.0#
4607             ExpectBound 2, -1, 0.0#
4608             ExpectBound 0, 1, 10.0#
4609             ExpectBound 1, 1, 15.0#
4610             ExpectBound 2, 1, 10.0#
        Case 10
4612             ExpectBound 0, -1, -10.0#
4613             ExpectBound 1, -1, -15.0#
4614             ExpectBound 2, -1, 0.0#
4615             ExpectBound 0, 1, 10.0#
4616             ExpectBound 1, 1, 15.0#
4617             ExpectBound 2, 1, 10.0#
        Case 11
4619             ExpectVolume 5990.0#
4620             ExpectBound 0, -1, -10.0#
4621             ExpectBound 1, -1, -15.0#
4622             ExpectBound 2, -1, 0.0#
4623             ExpectBound 0, 1, 10.0#
4624             ExpectBound 1, 1, 15.0#
4625             ExpectBound 2, 1, 10.0#
        Case 12
4627             ExpectVolume 5977.5#
4628             ExpectBound 0, -1, -10.0#
4629             ExpectBound 1, -1, -15.0#
4630             ExpectBound 2, -1, 0.0#
4631             ExpectBound 0, 1, 10.0#
4632             ExpectBound 1, 1, 15.0#
4633             ExpectBound 2, 1, 10.0#
        Case 13
4635             ExpectVolume 5980.0#
4636             ExpectBound 0, -1, -10.0#
4637             ExpectBound 1, -1, -15.0#
4638             ExpectBound 2, -1, 0.0#
4639             ExpectBound 0, 1, 10.0#
4640             ExpectBound 1, 1, 15.0#
4641             ExpectBound 2, 1, 10.0#
        Case 14
4643             ExpectVolume 5980.0#
4644             ExpectBound 0, -1, -10.0#
4645             ExpectBound 1, -1, -15.0#
4646             ExpectBound 2, -1, 0.0#
4647             ExpectBound 0, 1, 10.0#
4648             ExpectBound 1, 1, 15.0#
4649             ExpectBound 2, 1, 10.0#
        Case 15
4651             ExpectVolume 5976.91#
4652             ExpectBound 0, -1, -10.0#
4653             ExpectBound 1, -1, -15.0#
4654             ExpectBound 2, -1, 0.0#
4655             ExpectBound 0, 1, 10.0#
4656             ExpectBound 1, 1, 15.0#
4657             ExpectBound 2, 1, 10.0#
        Case 16
4659             ExpectVolume 5976.91#
4660             ExpectBound 0, -1, -10.0#
4661             ExpectBound 1, -1, -15.0#
4662             ExpectBound 2, -1, 0.0#
4663             ExpectBound 0, 1, 10.0#
4664             ExpectBound 1, 1, 15.0#
4665             ExpectBound 2, 1, 10.0#
        Case 17
4667             ExpectVolume 2098.5#
4668             ExpectBound 0, -1, -10.0#
4669             ExpectBound 1, -1, -15.0#
4670             ExpectBound 2, -1, 0.0#
4671             ExpectBound 0, 1, 10.0#
4672             ExpectBound 1, 1, 15.0#
4673             ExpectBound 2, 1, 10.0#
        Case 18
4675             ExpectVolume 2672.0#
4676             ExpectBound 0, -1, -10.0#
4677             ExpectBound 1, -1, -15.0#
4678             ExpectBound 2, -1, 0.0#
4679             ExpectBound 0, 1, 10.0#
4680             ExpectBound 1, 1, 15.0#
4681             ExpectBound 2, 1, 10.0#
        Case 19
4683             ExpectVolume 11623.01#
4684             ExpectBound 0, -1, 0.0#
4685             ExpectBound 1, -1, 0.0#
4686             ExpectBound 2, -1, 0.0#
4687             ExpectBound 0, 1, 60.0#
4688             ExpectBound 1, 1, 40.0#
4689             ExpectBound 2, 1, 5.0#
        Case 20
4691             ExpectVolume 11497.35#
4692             ExpectBound 0, -1, 0.0#
4693             ExpectBound 1, -1, 0.0#
4694             ExpectBound 2, -1, 0.0#
4695             ExpectBound 0, 1, 60.0#
4696             ExpectBound 1, 1, 40.0#
4697             ExpectBound 2, 1, 5.0#
        Case 21
4699             ExpectVolume 13288.94#
4700             ExpectBound 0, -1, -30.0#
4701             ExpectBound 1, -1, -30.0#
4702             ExpectBound 2, -1, 0.0#
4703             ExpectBound 0, 1, 30.0#
4704             ExpectBound 1, 1, 30.0#
4705             ExpectBound 2, 1, 5.0#
        Case 22
4707             ExpectVolume 13006.19#
4708             ExpectBound 0, -1, -30.0#
4709             ExpectBound 1, -1, -30.0#
4710             ExpectBound 2, -1, 0.0#
4711             ExpectBound 0, 1, 30.0#
4712             ExpectBound 1, 1, 30.0#
4713             ExpectBound 2, 1, 5.0#
        Case 23
4715             ExpectVolume 6250.0#
4716             ExpectBound 0, -1, -10.0#
4717             ExpectBound 1, -1, -20.0#
4718             ExpectBound 2, -1, 0.0#
4719             ExpectBound 0, 1, 10.0#
4720             ExpectBound 1, 1, 20.0#
4721             ExpectBound 2, 1, 10.0#
        Case 24
4723             ExpectVolume 6300.0#
4724             ExpectBound 0, -1, -10.0#
4725             ExpectBound 1, -1, -20.0#
4726             ExpectBound 2, -1, 0.0#
4727             ExpectBound 0, 1, 10.0#
4728             ExpectBound 1, 1, 20.0#
4729             ExpectBound 2, 1, 10.0#
        Case 25
4731             ExpectVolume 825.71#
        Case 26
4733             ExpectVolume 1290.17#
        Case 27
4735             ExpectBound 0, -1, -10.0#
4736             ExpectBound 1, -1, -10.0#
4737             ExpectBound 2, -1, 0.0#
4738             ExpectBound 0, 1, 10.0#
4739             ExpectBound 1, 1, 10.0#
4740             ExpectBound 2, 1, 30.0#
        Case 28
4742             ExpectBound 0, -1, -10.0#
4743             ExpectBound 1, -1, -10.0#
4744             ExpectBound 2, -1, 0.0#
4745             ExpectBound 0, 1, 10.0#
4746             ExpectBound 1, 1, 10.0#
4747             ExpectBound 2, 1, 40.0#
        Case 29
4749             ExpectVolume 6000.0#
4750             ExpectSize 0, 20.0#
4751             ExpectSize 1, 30.0#
4752             ExpectSize 2, 10.0#
        Case 30
4754             ExpectVolume 9375.0#
4755             ExpectSize 0, 25.0#
4756             ExpectSize 1, 30.0#
4757             ExpectSize 2, 12.5#
        Case 31
4759             ExpectVolume 392.7#
4760             ExpectBound 0, -1, -5.0#
4761             ExpectBound 1, -1, -5.0#
4762             ExpectBound 2, -1, 15.0#
4763             ExpectBound 0, 1, 5.0#
4764             ExpectBound 1, 1, 5.0#
4765             ExpectBound 2, 1, 20.0#
        Case 32
4767             ExpectVolume 392.7#
4768             ExpectBound 0, -1, -5.0#
4769             ExpectBound 1, -1, -5.0#
4770             ExpectBound 2, -1, 20.0#
4771             ExpectBound 0, 1, 5.0#
4772             ExpectBound 1, 1, 5.0#
4773             ExpectBound 2, 1, 25.0#
        Case 33
4775             ExpectVolume 299.43#
        Case 34
4777             ExpectVolume 318.09#
        Case 35
4779             ExpectVolume 6000.0#
4780             ExpectBound 0, -1, -10.0#
4781             ExpectBound 1, -1, -15.0#
4782             ExpectBound 2, -1, 0.0#
4783             ExpectBound 0, 1, 10.0#
4784             ExpectBound 1, 1, 15.0#
4785             ExpectBound 2, 1, 10.0#
        Case 36
4787             ExpectVolume 6000.0#
4788             ExpectBound 0, -1, -10.0#
4789             ExpectBound 1, -1, -15.0#
4790             ExpectBound 2, -1, 0.0#
4791             ExpectBound 0, 1, 10.0#
4792             ExpectBound 1, 1, 15.0#
4793             ExpectBound 2, 1, 10.0#
        Case 37
4795             ExpectVolume 392.7#
4796             ExpectSize 0, 5.0#
4797             ExpectSize 1, 5.0#
4798             ExpectSize 2, 20.0#
        Case 38
4800             ExpectVolume 12000.0#
4801             ExpectBound 0, -1, 0.0#
4802             ExpectBound 1, -1, 0.0#
4803             ExpectBound 2, -1, 0.0#
4804             ExpectBound 0, 1, 100.0#
4805             ExpectBound 1, 1, 60.0#
4806             ExpectBound 2, 1, 2.0#
4807             ExpectSheet "bend_radius", 1.0#
4808             ExpectSheet "k_factor", 0.44#
4809             ExpectSheet "thickness", 2.0#
        Case 39
4811             ExpectVolume 15000.0#
4812             ExpectBound 0, -1, 0.0#
4813             ExpectBound 1, -1, 0.0#
4814             ExpectBound 2, -1, 0.0#
4815             ExpectBound 0, 1, 100.0#
4816             ExpectBound 1, 1, 60.0#
4817             ExpectBound 2, 1, 2.5#
4818             ExpectSheet "bend_radius", 1.0#
4819             ExpectSheet "k_factor", 0.44#
4820             ExpectSheet "thickness", 2.5#
        Case 40
4822             ExpectVolume 15428.32#
4823             ExpectBound 0, -1, 0.0#
4824             ExpectBound 1, -1, 0.0#
4825             ExpectBound 2, -1, 0.0#
4826             ExpectBound 0, 1, 100.0#
4827             ExpectBound 2, 1, 20.0#
4828             ExpectSheet "bend_radius", 1.0#
4829             ExpectSheet "k_factor", 0.44#
4830             ExpectSheet "thickness", 2.0#
        Case 41
4832             ExpectVolume 16428.32#
4833             ExpectBound 0, -1, 0.0#
4834             ExpectBound 1, -1, 0.0#
4835             ExpectBound 2, -1, 0.0#
4836             ExpectBound 0, 1, 100.0#
4837             ExpectBound 2, 1, 25.0#
4838             ExpectSheet "bend_radius", 1.0#
4839             ExpectSheet "k_factor", 0.44#
4840             ExpectSheet "thickness", 2.0#
        Case 42
4842             ExpectSheet "bend_radius", 1.0#
4843             ExpectSheet "k_factor", 0.44#
4844             ExpectSheet "thickness", 2.0#
        Case 43
4846             ExpectSheet "bend_radius", 1.0#
4847             ExpectSheet "k_factor", 0.44#
4848             ExpectSheet "thickness", 2.0#
        Case 44
4850             ExpectSheet "bend_radius", 1.0#
4851             ExpectSheet "k_factor", 0.44#
4852             ExpectSheet "thickness", 2.0#
        Case 45
4854             ExpectBound 0, -1, 0.0#
4855             ExpectBound 1, -1, 0.0#
4856             ExpectBound 2, -1, 0.0#
4857             ExpectBound 0, 1, 100.0#
4858             ExpectBound 2, 1, 20.0#
4859             ExpectSheet "bend_radius", 1.0#
4860             ExpectSheet "k_factor", 0.44#
4861             ExpectSheet "thickness", 2.0#
        Case 46
4863             ExpectBound 0, -1, 0.0#
4864             ExpectBound 1, -1, 0.0#
4865             ExpectBound 2, -1, 0.0#
4866             ExpectBound 0, 1, 100.0#
4867             ExpectBound 2, 1, 20.0#
4868             ExpectSheet "bend_radius", 1.0#
4869             ExpectSheet "k_factor", 0.44#
4870             ExpectSheet "thickness", 2.0#
        Case 47
4872             ExpectVolume 15428.32#
4873             ExpectBound 0, -1, 0.0#
4874             ExpectBound 1, -1, 0.0#
4875             ExpectBound 2, -1, 0.0#
4876             ExpectBound 0, 1, 100.0#
4877             ExpectBound 2, 1, 20.0#
4878             ExpectSheet "bend_radius", 1.0#
4879             ExpectSheet "k_factor", 0.44#
4880             ExpectSheet "thickness", 2.0#
        Case 49
4882             ExpectBound 0, -1, 0.0#
4883             ExpectBound 1, -1, 0.0#
4884             ExpectBound 2, -1, 0.0#
4885             ExpectBound 2, 1, 20.0#
4886             ExpectSheet "bend_radius", 1.0#
4887             ExpectSheet "k_factor", 0.44#
4888             ExpectSheet "thickness", 2.0#
        Case 50
4890             ExpectBound 0, -1, 0.0#
4891             ExpectBound 1, -1, 0.0#
4892             ExpectBound 2, -1, 0.0#
4893             ExpectBound 2, 1, 20.0#
4894             ExpectSheet "bend_radius", 1.0#
4895             ExpectSheet "k_factor", 0.44#
4896             ExpectSheet "thickness", 2.0#
        Case 51
4898             ExpectBound 0, -1, 0.0#
4899             ExpectBound 1, -1, 0.0#
4900             ExpectBound 2, -1, 0.0#
4901             ExpectBound 2, 1, 20.0#
4902             ExpectSheet "bend_radius", 1.0#
4903             ExpectSheet "k_factor", 0.44#
4904             ExpectSheet "thickness", 2.0#
        Case 52
4906             ExpectBound 0, -1, 0.0#
4907             ExpectBound 1, -1, 0.0#
4908             ExpectBound 2, -1, 0.0#
4909             ExpectBound 2, 1, 20.0#
4910             ExpectSheet "bend_radius", 1.0#
4911             ExpectSheet "k_factor", 0.44#
4912             ExpectSheet "thickness", 2.0#
        Case 53
4914             ExpectBound 0, -1, 0.0#
4915             ExpectBound 1, -1, 0.0#
4916             ExpectBound 2, -1, 0.0#
4917             ExpectBound 2, 1, 20.0#
4918             ExpectSheet "bend_radius", 1.0#
4919             ExpectSheet "k_factor", 0.44#
4920             ExpectSheet "thickness", 2.0#
        Case 54
4922             ExpectBound 0, -1, 0.0#
4923             ExpectBound 1, -1, 0.0#
4924             ExpectBound 2, -1, 0.0#
4925             ExpectBound 2, 1, 20.0#
4926             ExpectSheet "bend_radius", 1.0#
4927             ExpectSheet "k_factor", 0.44#
4928             ExpectSheet "thickness", 2.0#
        Case 55
4930             ExpectVolume 16970.8#
4931             ExpectSheet "bend_radius", 1.0#
4932             ExpectSheet "k_factor", 0.44#
4933             ExpectSheet "thickness", 2.0#
        Case 56
4935             ExpectVolume 17027.88#
4936             ExpectSheet "bend_radius", 1.0#
4937             ExpectSheet "k_factor", 0.44#
4938             ExpectSheet "thickness", 2.0#
        Case 60
4940             ExpectVolume 16970.8#
4941             ExpectSheet "bend_radius", 1.0#
4942             ExpectSheet "k_factor", 0.44#
4943             ExpectSheet "thickness", 2.0#
        Case 61
4945             ExpectSheet "bend_radius", 1.0#
4946             ExpectSheet "k_factor", 0.44#
4947             ExpectSheet "thickness", 2.0#
        Case 62
4949             ExpectBound 0, -1, 0.0#
4950             ExpectBound 1, -1, 0.0#
4951             ExpectBound 2, -1, 0.0#
4952             ExpectBound 2, 1, 20.0#
4953             ExpectSheet "bend_radius", 1.0#
4954             ExpectSheet "k_factor", 0.44#
4955             ExpectSheet "thickness", 2.0#
        Case 63
4957             ExpectVolume 15428.32#
4958             ExpectSheet "bend_radius", 1.0#
4959             ExpectSheet "k_factor", 0.44#
4960             ExpectSheet "thickness", 2.0#
        Case 64
4962             ExpectVolume 15428.32#
4963             ExpectSheet "bend_radius", 1.0#
4964             ExpectSheet "k_factor", 0.44#
4965             ExpectSheet "thickness", 2.0#
        Case 65
4967             ExpectVolume 15428.32#
4968             ExpectSheet "bend_radius", 1.0#
4969             ExpectSheet "k_factor", 0.44#
4970             ExpectSheet "thickness", 2.0#
        Case 66
4972             ExpectVolume 15428.32#
4973             ExpectSheet "bend_radius", 1.0#
4974             ExpectSheet "k_factor", 0.44#
4975             ExpectSheet "thickness", 2.0#
        Case 67
4977             ExpectVolume 11996.14#
4978             ExpectBound 0, -1, 0.0#
4979             ExpectBound 1, -1, 0.0#
4980             ExpectBound 2, -1, 0.0#
4981             ExpectBound 0, 1, 100.0#
4982             ExpectBound 1, 1, 60.0#
4983             ExpectBound 2, 1, 2.0#
4984             ExpectSheet "bend_radius", 1.0#
4985             ExpectSheet "k_factor", 0.44#
4986             ExpectSheet "thickness", 2.0#
        Case 68
4988             ExpectVolume 11989.27#
4989             ExpectBound 0, -1, 0.0#
4990             ExpectBound 1, -1, 0.0#
4991             ExpectBound 2, -1, 0.0#
4992             ExpectBound 0, 1, 100.0#
4993             ExpectBound 1, 1, 60.0#
4994             ExpectBound 2, 1, 2.0#
4995             ExpectSheet "bend_radius", 1.0#
4996             ExpectSheet "k_factor", 0.44#
4997             ExpectSheet "thickness", 2.0#
        Case 69
4999             ExpectVolume 11984.55#
5000             ExpectBound 0, -1, 0.0#
5001             ExpectBound 1, -1, 0.0#
5002             ExpectBound 2, -1, 0.0#
5003             ExpectBound 0, 1, 100.0#
5004             ExpectBound 1, 1, 60.0#
5005             ExpectBound 2, 1, 2.0#
5006             ExpectSheet "bend_radius", 1.0#
5007             ExpectSheet "k_factor", 0.44#
5008             ExpectSheet "thickness", 2.0#
        Case 70
5010             ExpectVolume 11943.45#
5011             ExpectBound 0, -1, 0.0#
5012             ExpectBound 1, -1, 0.0#
5013             ExpectBound 2, -1, 0.0#
5014             ExpectBound 0, 1, 100.0#
5015             ExpectBound 1, 1, 60.0#
5016             ExpectBound 2, 1, 2.0#
5017             ExpectSheet "bend_radius", 1.0#
5018             ExpectSheet "k_factor", 0.44#
5019             ExpectSheet "thickness", 2.0#
        Case 71
5021             ExpectVolume 11830.35#
5022             ExpectBound 0, -1, 0.0#
5023             ExpectBound 1, -1, 0.0#
5024             ExpectBound 2, -1, 0.0#
5025             ExpectBound 0, 1, 100.0#
5026             ExpectBound 1, 1, 60.0#
5027             ExpectBound 2, 1, 2.0#
5028             ExpectSheet "bend_radius", 1.0#
5029             ExpectSheet "k_factor", 0.44#
5030             ExpectSheet "thickness", 2.0#
        Case 72
5032             ExpectVolume 11660.71#
5033             ExpectBound 0, -1, 0.0#
5034             ExpectBound 1, -1, 0.0#
5035             ExpectBound 2, -1, 0.0#
5036             ExpectBound 0, 1, 100.0#
5037             ExpectBound 1, 1, 60.0#
5038             ExpectBound 2, 1, 2.0#
5039             ExpectSheet "bend_radius", 1.0#
5040             ExpectSheet "k_factor", 0.44#
5041             ExpectSheet "thickness", 2.0#
        Case 73
5043             ExpectVolume 11660.71#
5044             ExpectBound 0, -1, 0.0#
5045             ExpectBound 1, -1, 0.0#
5046             ExpectBound 2, -1, 0.0#
5047             ExpectBound 0, 1, 100.0#
5048             ExpectBound 1, 1, 60.0#
5049             ExpectBound 2, 1, 2.0#
5050             ExpectSheet "bend_radius", 1.0#
5051             ExpectSheet "k_factor", 0.44#
5052             ExpectSheet "thickness", 2.0#
        Case 97
5054             ExpectVolume 792.06#
5055             ExpectBound 0, -1, -11.0#
5056             ExpectBound 1, -1, -0.997#
5057             ExpectBound 2, -1, -11.0#
5058             ExpectBound 0, 1, 11.0#
5059             ExpectBound 1, 1, 20.997#
5060             ExpectBound 2, 1, 11.0#
        Case 98
5062             ExpectVolume 792.06#
5063             ExpectBound 0, -1, -11.0#
5064             ExpectBound 1, -1, -20.997#
5065             ExpectBound 2, -1, -11.0#
5066             ExpectBound 0, 1, 11.0#
5067             ExpectBound 1, 1, 0.997#
5068             ExpectBound 2, 1, 11.0#
        Case 99
5070             ExpectVolume 792.06#
5071             ExpectBound 0, -1, -11.0#
5072             ExpectBound 1, -1, -0.997#
5073             ExpectBound 2, -1, -11.0#
5074             ExpectBound 0, 1, 11.0#
5075             ExpectBound 1, 1, 20.997#
5076             ExpectBound 2, 1, 11.0#
        Case 100
5078             ExpectVolume 792.06#
5079             ExpectBound 0, -1, -11.0#
5080             ExpectBound 1, -1, -0.997#
5081             ExpectBound 2, -1, -11.0#
5082             ExpectBound 0, 1, 11.0#
5083             ExpectBound 1, 1, 20.997#
5084             ExpectBound 2, 1, 11.0#
        Case 101
5086             ExpectVolume 792.06#
5087             ExpectBound 0, -1, -11.0#
5088             ExpectBound 1, -1, -0.997#
5089             ExpectBound 2, -1, -11.0#
5090             ExpectBound 0, 1, 11.0#
5091             ExpectBound 1, 1, 20.997#
5092             ExpectBound 2, 1, 11.0#
        Case 102
5094             ExpectVolume 1580.51#
5095             ExpectBound 1, -1, -1.0#
5096             ExpectBound 1, 1, 1.0#
5097             ExpectSize 0, 59.512#
5098             ExpectSize 1, 2.0#
5099             ExpectSize 2, 57.023#
        Case 103
5101             ExpectBound 1, -1, -0.997#
5102             ExpectBound 1, 1, 20.998#
5103             ExpectSize 0, 28.612#
5104             ExpectSize 1, 21.995#
5105             ExpectSize 2, 28.173#
        Case 104
5107             ExpectBound 0, -1, -11.0#
5108             ExpectBound 1, -1, -0.997#
5109             ExpectBound 2, -1, -11.0#
5110             ExpectBound 0, 1, 11.0#
5111             ExpectBound 2, 1, 11.0#
        Case 105
5113             ExpectVolume 9608.63#
5114             ExpectBound 0, -1, 0.0#
5115             ExpectBound 1, -1, 0.0#
5116             ExpectBound 2, -1, 0.0#
5117             ExpectBound 0, 1, 40.0#
5118             ExpectBound 1, 1, 30.0#
5119             ExpectBound 2, 1, 30.0#
    End Select
5121     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5125     Select Case index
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
        Case 104: CandidateCount = 4
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
5152     Select Case index
        Case 9
5154             If number = 1 Then CandidateName = "legacy-routes"
5155             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
5156             If number = 3 Then CandidateName = "featurefillet-newer-api"
5157             If number = 4 Then CandidateName = "featuredata-no-access"
        Case 10
5159             If number = 1 Then CandidateName = "legacy-routes"
5160             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
5161             If number = 3 Then CandidateName = "featurefillet-newer-api"
5162             If number = 4 Then CandidateName = "featuredata-no-access"
        Case 49
5164             If number = 1 Then CandidateName = "length-less-thickness"
5165             If number = 2 Then CandidateName = "profile-less-thickness"
5166             If number = 3 Then CandidateName = "offset-less-thickness"
5167             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5169             If number = 1 Then CandidateName = "length-less-thickness"
5170             If number = 2 Then CandidateName = "profile-less-thickness"
5171             If number = 3 Then CandidateName = "offset-less-thickness"
5172             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5174             If number = 1 Then CandidateName = "length-less-thickness"
5175             If number = 2 Then CandidateName = "profile-less-thickness"
5176             If number = 3 Then CandidateName = "offset-less-thickness"
5177             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5179             If number = 1 Then CandidateName = "length-less-thickness"
5180             If number = 2 Then CandidateName = "profile-less-thickness"
5181             If number = 3 Then CandidateName = "offset-less-thickness"
5182             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5184             If number = 1 Then CandidateName = "length-less-thickness"
5185             If number = 2 Then CandidateName = "profile-less-thickness"
5186             If number = 3 Then CandidateName = "offset-less-thickness"
5187             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5189             If number = 1 Then CandidateName = "length-less-thickness"
5190             If number = 2 Then CandidateName = "profile-less-thickness"
5191             If number = 3 Then CandidateName = "offset-less-thickness"
5192             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5194             If number = 1 Then CandidateName = "reverse-false"
5195             If number = 2 Then CandidateName = "reverse-true"
5196             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5197             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5199             If number = 1 Then CandidateName = "reverse-false"
5200             If number = 2 Then CandidateName = "reverse-true"
5201             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5202             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5204             If number = 1 Then CandidateName = "reverse-false"
5205             If number = 2 Then CandidateName = "reverse-true"
5206             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5207             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5209             If number = 1 Then CandidateName = "reverse-false"
5210             If number = 2 Then CandidateName = "reverse-true"
5211             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5212             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5214             If number = 1 Then CandidateName = "length-less-thickness"
5215             If number = 2 Then CandidateName = "profile-less-thickness"
5216             If number = 3 Then CandidateName = "offset-less-thickness"
5217             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5219             If number = 1 Then CandidateName = "edge-distance-align1"
5220             If number = 2 Then CandidateName = "edge-distance-align2"
5221             If number = 3 Then CandidateName = "face-distance-align1"
5222             If number = 4 Then CandidateName = "face-distance-align2"
5223             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5225             If number = 1 Then CandidateName = "edge-start-vertex"
5226             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5227             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5228             If number = 4 Then CandidateName = "curve-start-vertex"
5229             If number = 5 Then CandidateName = "edge-end-vertex"
5230             If number = 6 Then CandidateName = "origin-on-curve"
        Case 98
5232             If number = 1 Then CandidateName = "edge-start-vertex"
5233             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5234             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5235             If number = 4 Then CandidateName = "curve-start-vertex"
5236             If number = 5 Then CandidateName = "edge-end-vertex"
5237             If number = 6 Then CandidateName = "origin-on-curve"
        Case 99
5239             If number = 1 Then CandidateName = "edge-start-vertex"
5240             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5241             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5242             If number = 4 Then CandidateName = "curve-start-vertex"
5243             If number = 5 Then CandidateName = "edge-end-vertex"
5244             If number = 6 Then CandidateName = "origin-on-curve"
        Case 100
5246             If number = 1 Then CandidateName = "edge-start-vertex"
5247             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5248             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5249             If number = 4 Then CandidateName = "curve-start-vertex"
5250             If number = 5 Then CandidateName = "edge-end-vertex"
5251             If number = 6 Then CandidateName = "origin-on-curve"
        Case 101
5253             If number = 1 Then CandidateName = "edge-start-vertex"
5254             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5255             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5256             If number = 4 Then CandidateName = "curve-start-vertex"
5257             If number = 5 Then CandidateName = "edge-end-vertex"
5258             If number = 6 Then CandidateName = "origin-on-curve"
        Case 102
5260             If number = 1 Then CandidateName = "edge-start-vertex"
5261             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5262             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5263             If number = 4 Then CandidateName = "curve-start-vertex"
5264             If number = 5 Then CandidateName = "edge-end-vertex"
5265             If number = 6 Then CandidateName = "origin-on-curve"
        Case 103
5267             If number = 1 Then CandidateName = "edge-start-vertex"
5268             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5269             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5270             If number = 4 Then CandidateName = "curve-start-vertex"
5271             If number = 5 Then CandidateName = "edge-end-vertex"
5272             If number = 6 Then CandidateName = "origin-on-curve"
        Case 104
5274             If number = 1 Then CandidateName = "modify-definition-revolution"
5275             If number = 2 Then CandidateName = "modify-definition-height"
5276             If number = 3 Then CandidateName = "height-pitch-cumulative-height"
5277             If number = 4 Then CandidateName = "revolution-pitch-revolutions"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5282     Select Case index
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
5394     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5398     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5404     Select Case index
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
5480             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5481             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5483             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5484             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5486             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5487             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5489             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5490             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5492             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5493             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5495             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5496             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5498             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5499             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5501             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5502             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5504             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5505             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5507             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5508             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5510             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5511             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5513             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5514             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5516             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5517             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5519             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5520             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5522             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5523             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5525             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5526             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5528             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5529             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5531             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5532             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5534             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5535             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5537             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5538             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5540             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5541             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5543             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5544             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5546             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5547             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5558             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5563     Select Case index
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
5596     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5599     doc.ClearSelection2 True
5600     StartSketch "XY", Nothing, 0.0#
5601     p = LocalPoint(0.0#, 0.0#, 0.0#)
5602     q = p
5603     p(0) = p(0) - 0.01#
5604     p(1) = p(1) - 0.015#
5605     q(0) = q(0) + 0.01#
5606     q(1) = q(1) + 0.015#
5607     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5608     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5610     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5611     EndEntity
5612     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5613     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5614     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5616     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5618     doc.SketchManager.InsertSketch True
5619     Set feature = NewestFeature()
5620     Remember "0", feature
5621     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5622     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5624     doc.ClearSelection2 True
5625     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5627     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5629     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5630     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5638     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5641     doc.ClearSelection2 True
5642     StartSketch "XY", Nothing, 0.0#
5643     p = LocalPoint(0.0#, 0.0#, 0.0#)
5644     q = p
5645     p(0) = p(0) - 0.01#
5646     p(1) = p(1) - 0.015#
5647     q(0) = q(0) + 0.01#
5648     q(1) = q(1) + 0.015#
5649     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5650     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5652     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5653     EndEntity
5654     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5655     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5656     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5658     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5660     doc.SketchManager.InsertSketch True
5661     Set feature = NewestFeature()
5662     Remember "0", feature
5663     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5664     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5666     doc.ClearSelection2 True
5667     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5669     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5671     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5672     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5681     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5684     doc.ClearSelection2 True
5685     StartSketch "XZ", Nothing, 0.0#
5686     p = LocalPoint(0.02#, 0.0#, 0.0#)
5687     q = LocalPoint(0.03#, 0.0#, 0.04#)
5688     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5689     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5691     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5692     EndEntity
5693     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5694     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5695     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5697     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5699     doc.SketchManager.InsertSketch True
5700     Set feature = NewestFeature()
5701     Remember "0", feature
5702     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5705     doc.ClearSelection2 True
5706     Set feature = Ref("last")
5707     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5709     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5711     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5713     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5715     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5716     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5725     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5728     doc.ClearSelection2 True
5729     StartSketch "XZ", Nothing, 0.0#
5730     p = LocalPoint(0.02#, 0.0#, 0.0#)
5731     q = LocalPoint(0.03#, 0.0#, 0.04#)
5732     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5733     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5735     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5736     EndEntity
5737     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5738     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5739     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5741     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5743     doc.SketchManager.InsertSketch True
5744     Set feature = NewestFeature()
5745     Remember "0", feature
5746     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5749     doc.ClearSelection2 True
5750     Set feature = Ref("last")
5751     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5753     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5755     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5757     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5759     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5760     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5769     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5772     doc.ClearSelection2 True
5773     StartSketch "XY", Nothing, 0.0#
5774     p = LocalPoint(0.0#, 0.0#, 0.0#)
5775     q = p
5776     p(0) = p(0) - 0.01#
5777     p(1) = p(1) - 0.015#
5778     q(0) = q(0) + 0.01#
5779     q(1) = q(1) + 0.015#
5780     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5781     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5783     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5784     EndEntity
5785     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5786     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5787     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5789     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5791     doc.SketchManager.InsertSketch True
5792     Set feature = NewestFeature()
5793     Remember "0", feature
5794     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5795     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5797     doc.ClearSelection2 True
5798     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5800     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5802     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5803     Remember "1", feature
5804     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5807     doc.ClearSelection2 True
5808     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5809     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5811     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5812     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5821     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5824     doc.ClearSelection2 True
5825     StartSketch "XY", Nothing, 0.0#
5826     p = LocalPoint(0.0#, 0.0#, 0.0#)
5827     q = p
5828     p(0) = p(0) - 0.01#
5829     p(1) = p(1) - 0.015#
5830     q(0) = q(0) + 0.01#
5831     q(1) = q(1) + 0.015#
5832     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5833     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5835     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5836     EndEntity
5837     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5838     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5839     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5841     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5843     doc.SketchManager.InsertSketch True
5844     Set feature = NewestFeature()
5845     Remember "0", feature
5846     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5849     doc.ClearSelection2 True
5850     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5852     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5854     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5855     Remember "1", feature
5856     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5857     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5859     doc.ClearSelection2 True
5860     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5861     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5863     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5864     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5872     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5875     doc.ClearSelection2 True
5876     StartSketch "XY", Nothing, 0.0#
5877     p = LocalPoint(0.0#, 0.0#, 0.0#)
5878     q = p
5879     p(0) = p(0) - 0.01#
5880     p(1) = p(1) - 0.015#
5881     q(0) = q(0) + 0.01#
5882     q(1) = q(1) + 0.015#
5883     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5884     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5886     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5887     EndEntity
5888     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5889     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5890     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5892     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5894     doc.SketchManager.InsertSketch True
5895     Set feature = NewestFeature()
5896     Remember "0", feature
5897     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5900     doc.ClearSelection2 True
5901     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5903     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5905     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5906     Remember "1", feature
5907     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5908     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5910     doc.ClearSelection2 True
5911     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5913     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5914     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5915     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5923     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5926     doc.ClearSelection2 True
5927     StartSketch "XY", Nothing, 0.0#
5928     p = LocalPoint(0.0#, 0.0#, 0.0#)
5929     q = p
5930     p(0) = p(0) - 0.01#
5931     p(1) = p(1) - 0.015#
5932     q(0) = q(0) + 0.01#
5933     q(1) = q(1) + 0.015#
5934     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5935     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5937     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5938     EndEntity
5939     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5940     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5941     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5943     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5945     doc.SketchManager.InsertSketch True
5946     Set feature = NewestFeature()
5947     Remember "0", feature
5948     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5949     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5951     doc.ClearSelection2 True
5952     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5954     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5956     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5957     Remember "1", feature
5958     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5961     doc.ClearSelection2 True
5962     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5964     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5965     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5966     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5974     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5977     doc.ClearSelection2 True
5978     StartSketch "XY", Nothing, 0.0#
5979     p = LocalPoint(0.0#, 0.0#, 0.0#)
5980     q = p
5981     p(0) = p(0) - 0.01#
5982     p(1) = p(1) - 0.015#
5983     q(0) = q(0) + 0.01#
5984     q(1) = q(1) + 0.015#
5985     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5986     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5988     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5989     EndEntity
5990     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5991     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5992     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5994     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5996     doc.SketchManager.InsertSketch True
5997     Set feature = NewestFeature()
5998     Remember "0", feature
5999     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6000     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6002     doc.ClearSelection2 True
6003     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6005     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6007     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6008     Remember "1", feature
6009     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
6010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6012     doc.ClearSelection2 True
6013     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
6014     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6016     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
6017     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6018     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6028     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6029     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6031     doc.ClearSelection2 True
6032     StartSketch "XY", Nothing, 0.0#
6033     p = LocalPoint(0.0#, 0.0#, 0.0#)
6034     q = p
6035     p(0) = p(0) - 0.01#
6036     p(1) = p(1) - 0.015#
6037     q(0) = q(0) + 0.01#
6038     q(1) = q(1) + 0.015#
6039     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6040     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6042     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6043     EndEntity
6044     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6045     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6046     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6048     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6050     doc.SketchManager.InsertSketch True
6051     Set feature = NewestFeature()
6052     Remember "0", feature
6053     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6056     doc.ClearSelection2 True
6057     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6059     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6061     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6062     Remember "1", feature
6063     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6066     doc.ClearSelection2 True
6067     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6068     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6069     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
6070         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6071         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6073         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6074         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6075         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6077         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6079     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6080     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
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
6115     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6118     doc.ClearSelection2 True
6119     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6121     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6123     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6124     Remember "1", feature
6125     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6128     doc.ClearSelection2 True
6129     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6130     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6131     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
6132         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6133         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6135         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6136         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6137         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6139         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6141     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6142     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6150     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6153     doc.ClearSelection2 True
6154     StartSketch "XY", Nothing, 0.0#
6155     p = LocalPoint(0.0#, 0.0#, 0.0#)
6156     q = p
6157     p(0) = p(0) - 0.01#
6158     p(1) = p(1) - 0.015#
6159     q(0) = q(0) + 0.01#
6160     q(1) = q(1) + 0.015#
6161     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6162     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6164     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6165     EndEntity
6166     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6167     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6168     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6170     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6172     doc.SketchManager.InsertSketch True
6173     Set feature = NewestFeature()
6174     Remember "0", feature
6175     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6178     doc.ClearSelection2 True
6179     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6181     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6183     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6184     Remember "1", feature
6185     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6188     doc.ClearSelection2 True
6189     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6191     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6192     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6193     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6201     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6204     doc.ClearSelection2 True
6205     StartSketch "XY", Nothing, 0.0#
6206     p = LocalPoint(0.0#, 0.0#, 0.0#)
6207     q = p
6208     p(0) = p(0) - 0.01#
6209     p(1) = p(1) - 0.015#
6210     q(0) = q(0) + 0.01#
6211     q(1) = q(1) + 0.015#
6212     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6213     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6215     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6216     EndEntity
6217     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6218     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6219     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6221     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6223     doc.SketchManager.InsertSketch True
6224     Set feature = NewestFeature()
6225     Remember "0", feature
6226     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6229     doc.ClearSelection2 True
6230     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6232     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6234     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6235     Remember "1", feature
6236     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6239     doc.ClearSelection2 True
6240     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6242     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6243     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6244     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6252     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6255     doc.ClearSelection2 True
6256     StartSketch "XY", Nothing, 0.0#
6257     p = LocalPoint(0.0#, 0.0#, 0.0#)
6258     q = p
6259     p(0) = p(0) - 0.01#
6260     p(1) = p(1) - 0.015#
6261     q(0) = q(0) + 0.01#
6262     q(1) = q(1) + 0.015#
6263     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6264     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6266     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6267     EndEntity
6268     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6269     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6270     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6272     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6274     doc.SketchManager.InsertSketch True
6275     Set feature = NewestFeature()
6276     Remember "0", feature
6277     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6278     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6280     doc.ClearSelection2 True
6281     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6283     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6285     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6286     Remember "1", feature
6287     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6290     doc.ClearSelection2 True
6291     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6292     If swMajor >= 34 Then
6293         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6295         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6298         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6300     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6301     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6309     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6312     doc.ClearSelection2 True
6313     StartSketch "XY", Nothing, 0.0#
6314     p = LocalPoint(0.0#, 0.0#, 0.0#)
6315     q = p
6316     p(0) = p(0) - 0.01#
6317     p(1) = p(1) - 0.015#
6318     q(0) = q(0) + 0.01#
6319     q(1) = q(1) + 0.015#
6320     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6321     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6323     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6324     EndEntity
6325     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6326     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6327     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6329     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6331     doc.SketchManager.InsertSketch True
6332     Set feature = NewestFeature()
6333     Remember "0", feature
6334     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6335     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6337     doc.ClearSelection2 True
6338     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6340     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6342     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6343     Remember "1", feature
6344     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6347     doc.ClearSelection2 True
6348     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6349     If swMajor >= 34 Then
6350         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6352         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6355         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6357     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6358     Remember "2", feature
End Sub

Private Sub Build15()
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
6401     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6404     doc.ClearSelection2 True
6405     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6406     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6407     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6415     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6418     doc.ClearSelection2 True
6419     StartSketch "XY", Nothing, 0.0#
6420     p = LocalPoint(0.0#, 0.0#, 0.0#)
6421     q = p
6422     p(0) = p(0) - 0.01#
6423     p(1) = p(1) - 0.015#
6424     q(0) = q(0) + 0.01#
6425     q(1) = q(1) + 0.015#
6426     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6427     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6429     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6430     EndEntity
6431     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6432     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6433     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6435     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6437     doc.SketchManager.InsertSketch True
6438     Set feature = NewestFeature()
6439     Remember "0", feature
6440     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6443     doc.ClearSelection2 True
6444     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6446     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6448     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6449     Remember "1", feature
6450     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6453     doc.ClearSelection2 True
6454     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6455     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6456     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6464     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6465     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6467     doc.ClearSelection2 True
6468     StartSketch "XY", Nothing, 0.0#
6469     p = LocalPoint(0.0#, 0.0#, 0.0#)
6470     q = p
6471     p(0) = p(0) - 0.01#
6472     p(1) = p(1) - 0.015#
6473     q(0) = q(0) + 0.01#
6474     q(1) = q(1) + 0.015#
6475     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6476     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6478     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6479     EndEntity
6480     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6481     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6482     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6484     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6486     doc.SketchManager.InsertSketch True
6487     Set feature = NewestFeature()
6488     Remember "0", feature
6489     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6490     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6492     doc.ClearSelection2 True
6493     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6495     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6497     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6498     Remember "1", feature
6499     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6502     doc.ClearSelection2 True
6503     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6505     doc.InsertFeatureShell 0.0015#, False
6506     Set feature = NewestFeature()
6507     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6509     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6510     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6518     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6521     doc.ClearSelection2 True
6522     StartSketch "XY", Nothing, 0.0#
6523     p = LocalPoint(0.0#, 0.0#, 0.0#)
6524     q = p
6525     p(0) = p(0) - 0.01#
6526     p(1) = p(1) - 0.015#
6527     q(0) = q(0) + 0.01#
6528     q(1) = q(1) + 0.015#
6529     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6530     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6532     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6533     EndEntity
6534     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6535     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6536     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6538     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6540     doc.SketchManager.InsertSketch True
6541     Set feature = NewestFeature()
6542     Remember "0", feature
6543     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6546     doc.ClearSelection2 True
6547     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6549     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6551     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6552     Remember "1", feature
6553     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6556     doc.ClearSelection2 True
6557     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6559     doc.InsertFeatureShell 0.002#, False
6560     Set feature = NewestFeature()
6561     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6563     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6564     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6575     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6576     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6578     doc.ClearSelection2 True
6579     StartSketch "XY", Nothing, 0.0#
6580     p = LocalPoint(0.0#, 0.0#, 0.0#)
6581     q = LocalPoint(0.06#, 0.04#, 0.0#)
6582     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6583     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6585     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6586     EndEntity
6587     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6588     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6589     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6591     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6593     doc.SketchManager.InsertSketch True
6594     Set feature = NewestFeature()
6595     Remember "0", feature
6596     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6599     doc.ClearSelection2 True
6600     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6602     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6604     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6605     Remember "1", feature
6606     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6607     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6609     doc.ClearSelection2 True
6610     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6611     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6613     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6614     Remember "hole", feature
6615     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6618     doc.ClearSelection2 True
6619     Set axis1 = WorldAxis(1, 0, 0)
6620     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6622     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6624     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6626     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6627     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6629     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6631     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6632     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6643     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6646     doc.ClearSelection2 True
6647     StartSketch "XY", Nothing, 0.0#
6648     p = LocalPoint(0.0#, 0.0#, 0.0#)
6649     q = LocalPoint(0.06#, 0.04#, 0.0#)
6650     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6651     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6653     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6654     EndEntity
6655     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6656     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6657     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6659     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6661     doc.SketchManager.InsertSketch True
6662     Set feature = NewestFeature()
6663     Remember "0", feature
6664     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6667     doc.ClearSelection2 True
6668     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6670     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6672     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6673     Remember "1", feature
6674     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6677     doc.ClearSelection2 True
6678     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6679     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6681     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6682     Remember "hole", feature
6683     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6684     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6686     doc.ClearSelection2 True
6687     Set axis1 = WorldAxis(1, 0, 0)
6688     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6690     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6692     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6694     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6695     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6697     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6699     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6700     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6709     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6712     doc.ClearSelection2 True
6713     StartSketch "XY", Nothing, 0.0#
6714     p = LocalPoint(0.0#, 0.0#, 0.0#)
6715     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6716     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6718     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6719     EndEntity
6720     Require segment, "Sketch entity creation failed"
6721     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6723     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6725     doc.SketchManager.InsertSketch True
6726     Set feature = NewestFeature()
6727     Remember "0", feature
6728     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6731     doc.ClearSelection2 True
6732     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6734     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6736     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6737     Remember "1", feature
6738     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6741     doc.ClearSelection2 True
6742     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6743     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6745     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6746     Remember "hole", feature
6747     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6750     doc.ClearSelection2 True
6751     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6753     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6755     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6756     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6758     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6760     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6761     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6770     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6773     doc.ClearSelection2 True
6774     StartSketch "XY", Nothing, 0.0#
6775     p = LocalPoint(0.0#, 0.0#, 0.0#)
6776     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6777     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6779     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6780     EndEntity
6781     Require segment, "Sketch entity creation failed"
6782     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6784     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6786     doc.SketchManager.InsertSketch True
6787     Set feature = NewestFeature()
6788     Remember "0", feature
6789     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6792     doc.ClearSelection2 True
6793     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6795     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6797     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6798     Remember "1", feature
6799     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6802     doc.ClearSelection2 True
6803     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6804     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6806     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6807     Remember "hole", feature
6808     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6809     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6811     doc.ClearSelection2 True
6812     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6814     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6816     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6817     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6819     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6821     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6822     Remember "3", feature
End Sub

Private Sub Build23()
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
6865     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6868     doc.ClearSelection2 True
6869     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6870     p = LocalPoint(0.0#, 0.015#, 0.005#)
6871     q = p
6872     p(0) = p(0) - 0.0025#
6873     p(1) = p(1) - 0.0025#
6874     q(0) = q(0) + 0.0025#
6875     q(1) = q(1) + 0.0025#
6876     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6877     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6879     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6880     EndEntity
6881     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6882     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6883     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6885     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6887     doc.SketchManager.InsertSketch True
6888     Set feature = NewestFeature()
6889     Remember "boss_profile", feature
6890     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6893     doc.ClearSelection2 True
6894     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6896     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6898     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6899     Remember "boss", feature
6900     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6903     doc.ClearSelection2 True
6904     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6906     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6908     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6909     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6911     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6913     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6914     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6922     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6923     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6925     doc.ClearSelection2 True
6926     StartSketch "XY", Nothing, 0.0#
6927     p = LocalPoint(0.0#, 0.0#, 0.0#)
6928     q = p
6929     p(0) = p(0) - 0.01#
6930     p(1) = p(1) - 0.015#
6931     q(0) = q(0) + 0.01#
6932     q(1) = q(1) + 0.015#
6933     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6934     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6936     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6937     EndEntity
6938     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6939     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6940     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6942     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6944     doc.SketchManager.InsertSketch True
6945     Set feature = NewestFeature()
6946     Remember "0", feature
6947     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6950     doc.ClearSelection2 True
6951     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6953     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6955     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6956     Remember "1", feature
6957     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6960     doc.ClearSelection2 True
6961     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6962     p = LocalPoint(0.0#, 0.015#, 0.005#)
6963     q = p
6964     p(0) = p(0) - 0.003#
6965     p(1) = p(1) - 0.0025#
6966     q(0) = q(0) + 0.003#
6967     q(1) = q(1) + 0.0025#
6968     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6969     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6971     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6972     EndEntity
6973     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6974     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6975     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6977     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6979     doc.SketchManager.InsertSketch True
6980     Set feature = NewestFeature()
6981     Remember "boss_profile", feature
6982     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6985     doc.ClearSelection2 True
6986     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6988     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6990     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6991     Remember "boss", feature
6992     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6993     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6995     doc.ClearSelection2 True
6996     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6998     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7000     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7001     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7003     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7005     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7006     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7015     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7018     doc.ClearSelection2 True
7019     StartSketch "XY", Nothing, 0.0#
7020     p = LocalPoint(0.0#, 0.0#, 0.0#)
7021     q = LocalPoint(0.03#, 0.0#, 0.0#)
7022     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7023     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7025     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7026     EndEntity
7027     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7029     segment.ConstructionGeometry = False
7030     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7031     p = LocalPoint(0.03#, 0.0#, 0.0#)
7032     q = LocalPoint(0.04#, 0.01#, 0.0#)
7033     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7034     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7035     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7037     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7038     EndEntity
7039     Require segment, "Sketch entity creation failed"
7040     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7041     p = LocalPoint(0.04#, 0.01#, 0.0#)
7042     q = LocalPoint(0.04#, 0.03#, 0.0#)
7043     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7044     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7046     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7047     EndEntity
7048     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7050     segment.ConstructionGeometry = False
7051     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7053     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7055     doc.SketchManager.InsertSketch True
7056     Set feature = NewestFeature()
7057     Remember "path", feature
7058     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7061     doc.ClearSelection2 True
7062     StartSketch "YZ", Nothing, 0.0#
7063     p = LocalPoint(0.0#, 0.0#, 0.0#)
7064     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7065     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7067     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7068     EndEntity
7069     Require segment, "Sketch entity creation failed"
7070     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7072     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7074     doc.SketchManager.InsertSketch True
7075     Set feature = NewestFeature()
7076     Remember "profile", feature
7077     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7080     doc.ClearSelection2 True
7081     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7083     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7084     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7086     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7088     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7089     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7098     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7101     doc.ClearSelection2 True
7102     StartSketch "XY", Nothing, 0.0#
7103     p = LocalPoint(0.0#, 0.0#, 0.0#)
7104     q = LocalPoint(0.03#, 0.0#, 0.0#)
7105     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7106     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7108     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7109     EndEntity
7110     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7112     segment.ConstructionGeometry = False
7113     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7114     p = LocalPoint(0.03#, 0.0#, 0.0#)
7115     q = LocalPoint(0.04#, 0.01#, 0.0#)
7116     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7117     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7118     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7120     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7121     EndEntity
7122     Require segment, "Sketch entity creation failed"
7123     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7124     p = LocalPoint(0.04#, 0.01#, 0.0#)
7125     q = LocalPoint(0.04#, 0.03#, 0.0#)
7126     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7127     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7129     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7130     EndEntity
7131     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7133     segment.ConstructionGeometry = False
7134     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7136     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7138     doc.SketchManager.InsertSketch True
7139     Set feature = NewestFeature()
7140     Remember "path", feature
7141     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7144     doc.ClearSelection2 True
7145     StartSketch "YZ", Nothing, 0.0#
7146     p = LocalPoint(0.0#, 0.0#, 0.0#)
7147     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7148     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7150     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7151     EndEntity
7152     Require segment, "Sketch entity creation failed"
7153     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7155     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7157     doc.SketchManager.InsertSketch True
7158     Set feature = NewestFeature()
7159     Remember "profile", feature
7160     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7163     doc.ClearSelection2 True
7164     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7166     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7167     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7169     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7171     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7172     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7181     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7184     doc.ClearSelection2 True
7185     StartSketch "XY", Nothing, 0.0#
7186     p = LocalPoint(0.0#, 0.0#, 0.0#)
7187     q = p
7188     p(0) = p(0) - 0.01#
7189     p(1) = p(1) - 0.01#
7190     q(0) = q(0) + 0.01#
7191     q(1) = q(1) + 0.01#
7192     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7193     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7195     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7196     EndEntity
7197     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7198     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7199     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7201     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7203     doc.SketchManager.InsertSketch True
7204     Set feature = NewestFeature()
7205     Remember "bottom", feature
7206     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7207     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7209     doc.ClearSelection2 True
7210     StartSketch "XY", Nothing, 0.03#
7211     p = LocalPoint(0.0#, 0.0#, 0.03#)
7212     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7213     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7215     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7216     EndEntity
7217     Require segment, "Sketch entity creation failed"
7218     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7220     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7222     doc.SketchManager.InsertSketch True
7223     Set feature = NewestFeature()
7224     Remember "top", feature
7225     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7228     doc.ClearSelection2 True
7229     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7231     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7232     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7234     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7236     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7237     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7246     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7249     doc.ClearSelection2 True
7250     StartSketch "XY", Nothing, 0.0#
7251     p = LocalPoint(0.0#, 0.0#, 0.0#)
7252     q = p
7253     p(0) = p(0) - 0.01#
7254     p(1) = p(1) - 0.01#
7255     q(0) = q(0) + 0.01#
7256     q(1) = q(1) + 0.01#
7257     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7258     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7260     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7261     EndEntity
7262     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7263     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7264     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7266     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7268     doc.SketchManager.InsertSketch True
7269     Set feature = NewestFeature()
7270     Remember "bottom", feature
7271     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7274     doc.ClearSelection2 True
7275     StartSketch "XY", Nothing, 0.04#
7276     p = LocalPoint(0.0#, 0.0#, 0.04#)
7277     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7278     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7280     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7281     EndEntity
7282     Require segment, "Sketch entity creation failed"
7283     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7285     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7287     doc.SketchManager.InsertSketch True
7288     Set feature = NewestFeature()
7289     Remember "top", feature
7290     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7293     doc.ClearSelection2 True
7294     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7296     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7297     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7299     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7301     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7302     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7311     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7314     doc.ClearSelection2 True
7315     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7317     Set feature = doc.FirstFeature()
7318     Remember "0", feature
7319     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7322     doc.ClearSelection2 True
7323     StartSketch "XY", Nothing, 0.0#
7324     p = LocalPoint(0.0#, 0.0#, 0.0#)
7325     q = p
7326     p(0) = p(0) - 0.01#
7327     p(1) = p(1) - 0.015#
7328     q(0) = q(0) + 0.01#
7329     q(1) = q(1) + 0.015#
7330     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7331     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7333     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7334     EndEntity
7335     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7336     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7337     Set widthDimension = lastDimension
7338     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7340     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7342     doc.SketchManager.InsertSketch True
7343     Set feature = NewestFeature()
7344     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7345     Set widthDimension = Nothing
7346     Remember "1", feature
7347     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7350     doc.ClearSelection2 True
7351     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7353     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7355     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7356     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7358     Set display = feature.GetFirstDisplayDimension()
7359     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7361     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7362     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7371     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7372     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7374     doc.ClearSelection2 True
7375     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7377     Set feature = doc.FirstFeature()
7378     Remember "0", feature
7379     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7382     doc.ClearSelection2 True
7383     StartSketch "XY", Nothing, 0.0#
7384     p = LocalPoint(0.0#, 0.0#, 0.0#)
7385     q = p
7386     p(0) = p(0) - 0.0125#
7387     p(1) = p(1) - 0.015#
7388     q(0) = q(0) + 0.0125#
7389     q(1) = q(1) + 0.015#
7390     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7391     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7393     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7394     EndEntity
7395     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7396     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7397     Set widthDimension = lastDimension
7398     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7400     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7402     doc.SketchManager.InsertSketch True
7403     Set feature = NewestFeature()
7404     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7405     Set widthDimension = Nothing
7406     Remember "1", feature
7407     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7410     doc.ClearSelection2 True
7411     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7413     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7415     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7416     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7418     Set display = feature.GetFirstDisplayDimension()
7419     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7421     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7422     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7429     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7432     doc.ClearSelection2 True
7433     StartSketch "XY", Nothing, 0.015#
7434     p = LocalPoint(0.0#, 0.0#, 0.015#)
7435     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7436     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7438     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7439     EndEntity
7440     Require segment, "Sketch entity creation failed"
7441     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7443     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7445     doc.SketchManager.InsertSketch True
7446     Set feature = NewestFeature()
7447     Remember "0", feature
7448     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7451     doc.ClearSelection2 True
7452     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7454     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7456     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7457     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7464     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7465     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7467     doc.ClearSelection2 True
7468     StartSketch "XY", Nothing, 0.02#
7469     p = LocalPoint(0.0#, 0.0#, 0.02#)
7470     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7471     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7473     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7474     EndEntity
7475     Require segment, "Sketch entity creation failed"
7476     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7478     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7480     doc.SketchManager.InsertSketch True
7481     Set feature = NewestFeature()
7482     Remember "0", feature
7483     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7484     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7486     doc.ClearSelection2 True
7487     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7489     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7491     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7492     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7500     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7503     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7505     doc.SketchManager.Insert3DSketch True
7506     p = Array(0.0#, 0.0#, 0.0#)
7507     q = Array(0.02#, 0.0#, 0.0#)
7508     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7509     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7511     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7512     EndEntity
7513     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7515     segment.ConstructionGeometry = False
7516     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7517     p = Array(0.02#, 0.0#, 0.0#)
7518     q = Array(0.02#, 0.02#, 0.01#)
7519     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7520     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7522     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7523     EndEntity
7524     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7526     segment.ConstructionGeometry = False
7527     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7529     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7531     doc.SketchManager.Insert3DSketch True
7532     Set feature = NewestFeature()
7533     Remember "path", feature
7534     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7537     doc.ClearSelection2 True
7538     StartSketch "YZ", Nothing, 0.0#
7539     p = LocalPoint(0.0#, 0.0#, 0.0#)
7540     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7541     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7543     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7544     EndEntity
7545     Require segment, "Sketch entity creation failed"
7546     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7548     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7550     doc.SketchManager.InsertSketch True
7551     Set feature = NewestFeature()
7552     Remember "profile", feature
7553     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7556     doc.ClearSelection2 True
7557     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7559     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7560     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7562     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7564     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7565     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7573     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7576     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7578     doc.SketchManager.Insert3DSketch True
7579     p = Array(0.0#, 0.0#, 0.0#)
7580     q = Array(0.02#, 0.0#, 0.0#)
7581     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7582     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7584     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7585     EndEntity
7586     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7588     segment.ConstructionGeometry = False
7589     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7590     p = Array(0.02#, 0.0#, 0.0#)
7591     q = Array(0.02#, 0.02#, 0.015#)
7592     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7593     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7595     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7596     EndEntity
7597     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7599     segment.ConstructionGeometry = False
7600     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7602     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7604     doc.SketchManager.Insert3DSketch True
7605     Set feature = NewestFeature()
7606     Remember "path", feature
7607     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7610     doc.ClearSelection2 True
7611     StartSketch "YZ", Nothing, 0.0#
7612     p = LocalPoint(0.0#, 0.0#, 0.0#)
7613     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7614     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7616     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7617     EndEntity
7618     Require segment, "Sketch entity creation failed"
7619     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7621     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7623     doc.SketchManager.InsertSketch True
7624     Set feature = NewestFeature()
7625     Remember "profile", feature
7626     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7629     doc.ClearSelection2 True
7630     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7632     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7633     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7635     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7637     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7638     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7647     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7650     doc.ClearSelection2 True
7651     StartSketch "XY", Nothing, 0.0#
7652     p = LocalPoint(0.0#, 0.0#, 0.0#)
7653     q = p
7654     p(0) = p(0) - 0.01#
7655     p(1) = p(1) - 0.015#
7656     q(0) = q(0) + 0.01#
7657     q(1) = q(1) + 0.015#
7658     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7659     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7661     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7662     EndEntity
7663     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7664     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7665     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7667     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7669     doc.SketchManager.InsertSketch True
7670     Set feature = NewestFeature()
7671     Remember "0", feature
7672     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7675     doc.ClearSelection2 True
7676     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7678     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7680     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7681     Remember "1", feature
7682     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7685     doc.ClearSelection2 True
7686     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7688     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7690     doc.GraphicsRedraw2
7691     Set feature = lastFeature
7692     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7701     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7704     doc.ClearSelection2 True
7705     StartSketch "XY", Nothing, 0.0#
7706     p = LocalPoint(0.0#, 0.0#, 0.0#)
7707     q = p
7708     p(0) = p(0) - 0.01#
7709     p(1) = p(1) - 0.015#
7710     q(0) = q(0) + 0.01#
7711     q(1) = q(1) + 0.015#
7712     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7713     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7715     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7716     EndEntity
7717     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7718     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7719     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7721     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7723     doc.SketchManager.InsertSketch True
7724     Set feature = NewestFeature()
7725     Remember "0", feature
7726     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7727     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7729     doc.ClearSelection2 True
7730     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7732     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7734     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7735     Remember "1", feature
7736     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7739     doc.ClearSelection2 True
7740     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7742     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7744     doc.GraphicsRedraw2
7745     Set feature = lastFeature
7746     Remember "2", feature
7747     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7750     doc.ClearSelection2 True
7751     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7753     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7755     doc.GraphicsRedraw2
7756     Set feature = lastFeature
7757     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7764     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7765     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7767     doc.ClearSelection2 True
7768     StartSketch "XY", Nothing, 0.0#
7769     p = LocalPoint(0.0#, 0.0#, 0.0#)
7770     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7771     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7773     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7774     EndEntity
7775     Require segment, "Sketch entity creation failed"
7776     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7778     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7780     doc.SketchManager.InsertSketch True
7781     Set feature = NewestFeature()
7782     Remember "0", feature
7783     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7786     doc.ClearSelection2 True
7787     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7789     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7791     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7792     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7800     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7803     doc.ClearSelection2 True
7804     StartSketch "XY", Nothing, 0.0#
7805     p = LocalPoint(0.0#, 0.0#, 0.0#)
7806     q = LocalPoint(0.1#, 0.06#, 0.0#)
7807     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7808     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7810     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7811     EndEntity
7812     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7813     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7814     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7816     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7818     doc.SketchManager.InsertSketch True
7819     Set feature = NewestFeature()
7820     Remember "0", feature
7821     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7824     doc.ClearSelection2 True
7825     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7826     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7834     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7835     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7837     doc.ClearSelection2 True
7838     StartSketch "XY", Nothing, 0.0#
7839     p = LocalPoint(0.0#, 0.0#, 0.0#)
7840     q = LocalPoint(0.1#, 0.06#, 0.0#)
7841     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7842     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7844     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7845     EndEntity
7846     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7847     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7848     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7850     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7852     doc.SketchManager.InsertSketch True
7853     Set feature = NewestFeature()
7854     Remember "0", feature
7855     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7858     doc.ClearSelection2 True
7859     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7860     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7869     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7872     doc.ClearSelection2 True
7873     StartSketch "XY", Nothing, 0.0#
7874     p = LocalPoint(0.0#, 0.0#, 0.0#)
7875     q = LocalPoint(0.1#, 0.06#, 0.0#)
7876     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7877     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7879     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7880     EndEntity
7881     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7882     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7883     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7885     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7887     doc.SketchManager.InsertSketch True
7888     Set feature = NewestFeature()
7889     Remember "0", feature
7890     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7893     doc.ClearSelection2 True
7894     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7895     Remember "1", feature
7896     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7899     doc.ClearSelection2 True
7900     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7901     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7902     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7911     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7914     doc.ClearSelection2 True
7915     StartSketch "XY", Nothing, 0.0#
7916     p = LocalPoint(0.0#, 0.0#, 0.0#)
7917     q = LocalPoint(0.1#, 0.06#, 0.0#)
7918     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7919     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7921     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7922     EndEntity
7923     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7924     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7925     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7927     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7929     doc.SketchManager.InsertSketch True
7930     Set feature = NewestFeature()
7931     Remember "0", feature
7932     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7933     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7935     doc.ClearSelection2 True
7936     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7937     Remember "1", feature
7938     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7941     doc.ClearSelection2 True
7942     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7943     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7944     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7953     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7954     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7956     doc.ClearSelection2 True
7957     StartSketch "XY", Nothing, 0.0#
7958     p = LocalPoint(0.0#, 0.0#, 0.0#)
7959     q = LocalPoint(0.1#, 0.06#, 0.0#)
7960     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7961     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7963     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7964     EndEntity
7965     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7966     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7967     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7969     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7971     doc.SketchManager.InsertSketch True
7972     Set feature = NewestFeature()
7973     Remember "0", feature
7974     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7977     doc.ClearSelection2 True
7978     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7979     Remember "1", feature
7980     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7983     doc.ClearSelection2 True
7984     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7985     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7986     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
8022     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8023     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8025     doc.ClearSelection2 True
8026     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8027     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8028     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8037     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8040     doc.ClearSelection2 True
8041     StartSketch "XY", Nothing, 0.0#
8042     p = LocalPoint(0.0#, 0.0#, 0.0#)
8043     q = LocalPoint(0.1#, 0.06#, 0.0#)
8044     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8045     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8047     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8048     EndEntity
8049     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8050     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8051     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8053     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8055     doc.SketchManager.InsertSketch True
8056     Set feature = NewestFeature()
8057     Remember "0", feature
8058     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8061     doc.ClearSelection2 True
8062     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8063     Remember "1", feature
8064     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8065     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8067     doc.ClearSelection2 True
8068     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8069     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
8070     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8080     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8083     doc.ClearSelection2 True
8084     StartSketch "XY", Nothing, 0.0#
8085     p = LocalPoint(0.0#, 0.0#, 0.0#)
8086     q = LocalPoint(0.1#, 0.06#, 0.0#)
8087     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8088     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8090     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8091     EndEntity
8092     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8093     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8094     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8096     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8098     doc.SketchManager.InsertSketch True
8099     Set feature = NewestFeature()
8100     Remember "0", feature
8101     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8104     doc.ClearSelection2 True
8105     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8106     Remember "1", feature
8107     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8110     doc.ClearSelection2 True
8111     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8112     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8113     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8114     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8124     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8125     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8127     doc.ClearSelection2 True
8128     StartSketch "XY", Nothing, 0.0#
8129     p = LocalPoint(0.0#, 0.0#, 0.0#)
8130     q = LocalPoint(0.1#, 0.06#, 0.0#)
8131     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8132     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8134     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8135     EndEntity
8136     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8137     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8138     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8140     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8142     doc.SketchManager.InsertSketch True
8143     Set feature = NewestFeature()
8144     Remember "0", feature
8145     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8148     doc.ClearSelection2 True
8149     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8150     Remember "1", feature
8151     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8154     doc.ClearSelection2 True
8155     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8156     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8157     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8158     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8167     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8170     doc.ClearSelection2 True
8171     StartSketch "XY", Nothing, 0.0#
8172     p = LocalPoint(0.0#, 0.0#, 0.0#)
8173     q = LocalPoint(0.1#, 0.06#, 0.0#)
8174     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8175     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8177     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8178     EndEntity
8179     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8180     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8181     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8183     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8185     doc.SketchManager.InsertSketch True
8186     Set feature = NewestFeature()
8187     Remember "0", feature
8188     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8191     doc.ClearSelection2 True
8192     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8193     Remember "1", feature
8194     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8195     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8197     doc.ClearSelection2 True
8198     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8199     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8200     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8213     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8214     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8216     doc.ClearSelection2 True
8217     StartSketch "XY", Nothing, 0.0#
8218     p = LocalPoint(0.0#, 0.0#, 0.0#)
8219     q = LocalPoint(0.1#, 0.06#, 0.0#)
8220     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8221     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8223     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8224     EndEntity
8225     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8226     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8227     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8229     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8231     doc.SketchManager.InsertSketch True
8232     Set feature = NewestFeature()
8233     Remember "0", feature
8234     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8237     doc.ClearSelection2 True
8238     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8239     Remember "1", feature
8240     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8243     doc.ClearSelection2 True
8244     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8245     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8246     Set flangeEdges(0) = segment
8247     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8248     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8249     Set flangeEdges(1) = segment
8250     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8251     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8252     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8253     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8262     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8265     doc.ClearSelection2 True
8266     StartSketch "XY", Nothing, 0.0#
8267     p = LocalPoint(0.0#, 0.0#, 0.0#)
8268     q = LocalPoint(0.1#, 0.06#, 0.0#)
8269     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8270     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8272     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8273     EndEntity
8274     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8275     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8276     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8278     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8280     doc.SketchManager.InsertSketch True
8281     Set feature = NewestFeature()
8282     Remember "0", feature
8283     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8286     doc.ClearSelection2 True
8287     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8288     Remember "1", feature
8289     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8292     doc.ClearSelection2 True
8293     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8294     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8295     Set flangeEdges(0) = segment
8296     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8297     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8298     Set flangeEdges(1) = segment
8299     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8300     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8301     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8302     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8311     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8314     doc.ClearSelection2 True
8315     StartSketch "XY", Nothing, 0.0#
8316     p = LocalPoint(0.0#, 0.0#, 0.0#)
8317     q = LocalPoint(0.1#, 0.06#, 0.0#)
8318     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8319     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8321     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8322     EndEntity
8323     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8324     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8325     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8327     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8329     doc.SketchManager.InsertSketch True
8330     Set feature = NewestFeature()
8331     Remember "0", feature
8332     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8335     doc.ClearSelection2 True
8336     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8337     Remember "1", feature
8338     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8339     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8341     doc.ClearSelection2 True
8342     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8343     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8344     Set flangeEdges(0) = segment
8345     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8346     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8347     Set flangeEdges(1) = segment
8348     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8349     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8350     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8351     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8360     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8361     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8363     doc.ClearSelection2 True
8364     StartSketch "XY", Nothing, 0.0#
8365     p = LocalPoint(0.0#, 0.0#, 0.0#)
8366     q = LocalPoint(0.1#, 0.06#, 0.0#)
8367     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8368     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8370     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8371     EndEntity
8372     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8373     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8374     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8376     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8378     doc.SketchManager.InsertSketch True
8379     Set feature = NewestFeature()
8380     Remember "0", feature
8381     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8384     doc.ClearSelection2 True
8385     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8386     Remember "1", feature
8387     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8388     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8390     doc.ClearSelection2 True
8391     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8392     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8393     Set flangeEdges(0) = segment
8394     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8395     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8396     Set flangeEdges(1) = segment
8397     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8398     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8399     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8400     Remember "2", feature
End Sub

Private Sub Build53()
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
8436     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8439     doc.ClearSelection2 True
8440     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8441     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8442     Set flangeEdges(0) = segment
8443     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8444     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8445     Set flangeEdges(1) = segment
8446     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8447     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8448     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8449     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8458     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8459     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8461     doc.ClearSelection2 True
8462     StartSketch "XY", Nothing, 0.0#
8463     p = LocalPoint(0.0#, 0.0#, 0.0#)
8464     q = LocalPoint(0.1#, 0.06#, 0.0#)
8465     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8466     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8468     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8469     EndEntity
8470     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8471     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8472     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8474     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8476     doc.SketchManager.InsertSketch True
8477     Set feature = NewestFeature()
8478     Remember "0", feature
8479     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8482     doc.ClearSelection2 True
8483     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8484     Remember "1", feature
8485     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8488     doc.ClearSelection2 True
8489     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8490     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8491     Set flangeEdges(0) = segment
8492     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8493     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8494     Set flangeEdges(1) = segment
8495     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8496     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8497     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8498     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8507     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8508     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8510     doc.ClearSelection2 True
8511     StartSketch "XY", Nothing, 0.0#
8512     p = LocalPoint(0.0#, 0.0#, 0.0#)
8513     q = LocalPoint(0.1#, 0.06#, 0.0#)
8514     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8515     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8517     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8518     EndEntity
8519     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8520     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8521     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8523     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8525     doc.SketchManager.InsertSketch True
8526     Set feature = NewestFeature()
8527     Remember "0", feature
8528     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8531     doc.ClearSelection2 True
8532     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8533     Remember "1", feature
8534     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8537     doc.ClearSelection2 True
8538     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8539     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8540     Remember "2", feature
8541     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8542     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8544     doc.ClearSelection2 True
8545     p = Array(0.05#, 0.06#, 0.022#)
8546     p(2) = FlangeTop(p(2), 2, 1)
8547     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8548     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8557     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8558     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8560     doc.ClearSelection2 True
8561     StartSketch "XY", Nothing, 0.0#
8562     p = LocalPoint(0.0#, 0.0#, 0.0#)
8563     q = LocalPoint(0.1#, 0.06#, 0.0#)
8564     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8565     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8567     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8568     EndEntity
8569     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8570     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8571     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8573     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8575     doc.SketchManager.InsertSketch True
8576     Set feature = NewestFeature()
8577     Remember "0", feature
8578     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8581     doc.ClearSelection2 True
8582     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8583     Remember "1", feature
8584     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8587     doc.ClearSelection2 True
8588     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8589     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8590     Remember "2", feature
8591     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8594     doc.ClearSelection2 True
8595     p = Array(0.05#, 0.06#, 0.022#)
8596     p(2) = FlangeTop(p(2), 2, 1)
8597     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8598     Remember "3", feature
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
8646     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8649     doc.ClearSelection2 True
8650     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8651     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8652     Remember "2", feature
8653     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8656     doc.ClearSelection2 True
8657     p = Array(0.05#, 0.06#, 0.022#)
8658     p(2) = FlangeTop(p(2), 2, 1)
8659     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8660     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8669     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8672     doc.ClearSelection2 True
8673     StartSketch "XY", Nothing, 0.0#
8674     p = LocalPoint(0.0#, 0.0#, 0.0#)
8675     q = LocalPoint(0.1#, 0.06#, 0.0#)
8676     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8677     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8679     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8680     EndEntity
8681     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8682     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8683     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8685     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8687     doc.SketchManager.InsertSketch True
8688     Set feature = NewestFeature()
8689     Remember "0", feature
8690     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8693     doc.ClearSelection2 True
8694     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8695     Remember "1", feature
8696     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8697     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8699     doc.ClearSelection2 True
8700     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8701     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8702     Remember "2", feature
8703     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8706     doc.ClearSelection2 True
8707     p = Array(0.05#, 0.06#, 0.022#)
8708     p(2) = FlangeTop(p(2), 2, 1)
8709     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8710     Remember "3", feature
End Sub

Private Sub Build62()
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
8746     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8749     doc.ClearSelection2 True
8750     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8751     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8752     Set flangeEdges(0) = segment
8753     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8754     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8755     Set flangeEdges(1) = segment
8756     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8757     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8758     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8759     Remember "2", feature
8760     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8763     doc.ClearSelection2 True
8764     Set feature = FoldedFlatPattern()
8765     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8774     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8775     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8777     doc.ClearSelection2 True
8778     StartSketch "XY", Nothing, 0.0#
8779     p = LocalPoint(0.0#, 0.0#, 0.0#)
8780     q = LocalPoint(0.1#, 0.06#, 0.0#)
8781     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8782     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8784     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8785     EndEntity
8786     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8787     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8788     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8790     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8792     doc.SketchManager.InsertSketch True
8793     Set feature = NewestFeature()
8794     Remember "0", feature
8795     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8798     doc.ClearSelection2 True
8799     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8800     Remember "1", feature
8801     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8804     doc.ClearSelection2 True
8805     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8806     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8807     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8816     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8819     doc.ClearSelection2 True
8820     StartSketch "XY", Nothing, 0.0#
8821     p = LocalPoint(0.0#, 0.0#, 0.0#)
8822     q = LocalPoint(0.1#, 0.06#, 0.0#)
8823     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8824     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8826     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8827     EndEntity
8828     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8829     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8830     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8832     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8834     doc.SketchManager.InsertSketch True
8835     Set feature = NewestFeature()
8836     Remember "0", feature
8837     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8838     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8840     doc.ClearSelection2 True
8841     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8842     Remember "1", feature
8843     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8846     doc.ClearSelection2 True
8847     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8848     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8849     Remember "2", feature
End Sub

Private Sub Build65()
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
8885     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8888     doc.ClearSelection2 True
8889     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8890     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8891     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8900     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8903     doc.ClearSelection2 True
8904     StartSketch "XY", Nothing, 0.0#
8905     p = LocalPoint(0.0#, 0.0#, 0.0#)
8906     q = LocalPoint(0.1#, 0.06#, 0.0#)
8907     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8908     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8910     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8911     EndEntity
8912     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8913     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8914     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8916     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8918     doc.SketchManager.InsertSketch True
8919     Set feature = NewestFeature()
8920     Remember "0", feature
8921     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8924     doc.ClearSelection2 True
8925     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8926     Remember "1", feature
8927     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8930     doc.ClearSelection2 True
8931     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8932     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8933     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8941     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8944     doc.ClearSelection2 True
8945     StartSketch "XY", Nothing, 0.0#
8946     p = LocalPoint(0.0#, 0.0#, 0.0#)
8947     q = LocalPoint(0.1#, 0.06#, 0.0#)
8948     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8949     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8951     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8952     EndEntity
8953     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8954     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8955     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8957     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8959     doc.SketchManager.InsertSketch True
8960     Set feature = NewestFeature()
8961     Remember "0", feature
8962     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8965     doc.ClearSelection2 True
8966     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8967     Remember "1", feature
8968     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8971     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8973     doc.ClearSelection2 True
8974     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8975     Set feature = BreakCornerFeature(0.003#)
8976     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8984     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8985     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8987     doc.ClearSelection2 True
8988     StartSketch "XY", Nothing, 0.0#
8989     p = LocalPoint(0.0#, 0.0#, 0.0#)
8990     q = LocalPoint(0.1#, 0.06#, 0.0#)
8991     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8992     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8994     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8995     EndEntity
8996     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8997     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8998     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9000     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9002     doc.SketchManager.InsertSketch True
9003     Set feature = NewestFeature()
9004     Remember "0", feature
9005     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9008     doc.ClearSelection2 True
9009     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9010     Remember "1", feature
9011     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9014     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9016     doc.ClearSelection2 True
9017     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
9018     Set feature = BreakCornerFeature(0.005#)
9019     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
9027     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9030     doc.ClearSelection2 True
9031     StartSketch "XY", Nothing, 0.0#
9032     p = LocalPoint(0.0#, 0.0#, 0.0#)
9033     q = LocalPoint(0.1#, 0.06#, 0.0#)
9034     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9035     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9037     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9038     EndEntity
9039     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9040     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9041     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9043     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9045     doc.SketchManager.InsertSketch True
9046     Set feature = NewestFeature()
9047     Remember "0", feature
9048     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9049     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9051     doc.ClearSelection2 True
9052     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9053     Remember "1", feature
9054     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9055     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9057     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9059     doc.ClearSelection2 True
9060     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9061     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9062     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9063     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9064     Set feature = BreakCornerFeature(0.003#)
9065     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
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
9101     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9104     doc.ClearSelection2 True
9105     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9106     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9108     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9109     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9120     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9123     doc.ClearSelection2 True
9124     StartSketch "XY", Nothing, 0.0#
9125     p = LocalPoint(0.0#, 0.0#, 0.0#)
9126     q = LocalPoint(0.1#, 0.06#, 0.0#)
9127     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9128     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9130     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9131     EndEntity
9132     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9133     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9134     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9136     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9138     doc.SketchManager.InsertSketch True
9139     Set feature = NewestFeature()
9140     Remember "0", feature
9141     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9144     doc.ClearSelection2 True
9145     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9146     Remember "1", feature
9147     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9150     doc.ClearSelection2 True
9151     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9152     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9154     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9155     Remember "hole", feature
9156     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9159     doc.ClearSelection2 True
9160     Set axis1 = WorldAxis(1, 0, 0)
9161     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9163     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9165     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9167     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9168     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9170     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9172     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9173     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9184     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9187     doc.ClearSelection2 True
9188     StartSketch "XY", Nothing, 0.0#
9189     p = LocalPoint(0.0#, 0.0#, 0.0#)
9190     q = LocalPoint(0.1#, 0.06#, 0.0#)
9191     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9192     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9194     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9195     EndEntity
9196     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9197     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9198     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9202     doc.SketchManager.InsertSketch True
9203     Set feature = NewestFeature()
9204     Remember "0", feature
9205     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9208     doc.ClearSelection2 True
9209     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9210     Remember "1", feature
9211     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9214     doc.ClearSelection2 True
9215     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9216     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9218     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9219     Remember "hole", feature
9220     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9223     doc.ClearSelection2 True
9224     Set axis1 = WorldAxis(1, 0, 0)
9225     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9227     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9229     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9231     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9232     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9234     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9236     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9237     Remember "pattern", feature
9238     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9239     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9241     doc.ClearSelection2 True
9242     Set feature = ReferencePlane("YZ", 0.05#)
9243     Remember "4", feature
9244     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9247     doc.ClearSelection2 True
9248     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9250     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9252     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9253     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9255     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9256     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9258     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9260     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9261     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
9299     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9302     doc.ClearSelection2 True
9303     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9304     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9306     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9307     Remember "hole", feature
9308     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9311     doc.ClearSelection2 True
9312     Set axis1 = WorldAxis(1, 0, 0)
9313     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9315     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9317     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9319     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9320     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9322     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9324     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9325     Remember "pattern", feature
9326     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9329     doc.ClearSelection2 True
9330     Set feature = ReferencePlane("YZ", 0.05#)
9331     Remember "4", feature
9332     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9335     doc.ClearSelection2 True
9336     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9338     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9340     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9341     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9343     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9344     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9346     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9348     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9349     Remember "5", feature
9350     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9351     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9353     doc.ClearSelection2 True
9354     Set feature = FoldedFlatPattern()
9355     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9361     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9362     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9364     doc.ClearSelection2 True
9365     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9366     Set feature = InsertComponent("P01a", "block", transform, True)
9367     Remember "0", feature
9368     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9369     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9371     doc.ClearSelection2 True
9372     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9373     Set feature = InsertComponent("P02a", "ring", transform, False)
9374     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9380     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9383     doc.ClearSelection2 True
9384     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9385     Set feature = InsertComponent("P01a", "block", transform, True)
9386     Remember "0", feature
9387     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9388     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9390     doc.ClearSelection2 True
9391     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9392     Set feature = InsertComponent("P02a", "ring", transform, False)
9393     Remember "1", feature
9394     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9397     doc.ClearSelection2 True
9398     Set feature = components("block")
9399     Ground feature, False
9400     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9406     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9409     doc.ClearSelection2 True
9410     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9411     Set feature = InsertComponent("P01a", "block", transform, True)
9412     Remember "0", feature
9413     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9416     doc.ClearSelection2 True
9417     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9418     Set feature = InsertComponent("P02a", "ring", transform, False)
9419     Remember "1", feature
9420     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9421     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9423     doc.ClearSelection2 True
9424     Set feature = components("ring")
9425     Ground feature, True
9426     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9432     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9433     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9435     doc.ClearSelection2 True
9436     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9437     Set feature = InsertComponent("P01a", "block", transform, True)
9438     Remember "0", feature
9439     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9440     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9442     doc.ClearSelection2 True
9443     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9444     Set feature = InsertComponent("P02a", "ring", transform, False)
9445     Remember "1", feature
9446     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9449     doc.ClearSelection2 True
9450     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9452     feature.Visible = 0
9453     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9459     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9462     doc.ClearSelection2 True
9463     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9464     Set feature = InsertComponent("P01a", "block", transform, True)
9465     Remember "0", feature
9466     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9469     doc.ClearSelection2 True
9470     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9471     Set feature = InsertComponent("P02a", "ring", transform, False)
9472     Remember "1", feature
9473     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9474     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9476     doc.ClearSelection2 True
9477     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9479     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9480     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9486     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9487     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9489     doc.ClearSelection2 True
9490     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9491     Set feature = InsertComponent("P01a", "block", transform, True)
9492     Remember "0", feature
9493     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9496     doc.ClearSelection2 True
9497     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9498     Set feature = InsertComponent("P02a", "ring", transform, False)
9499     Remember "1", feature
9500     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9503     doc.ClearSelection2 True
9504     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9506     doc.ClearSelection2 True
9507     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9508     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9509     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9510     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9516     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9519     doc.ClearSelection2 True
9520     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9521     Set feature = InsertComponent("P01a", "block", transform, True)
9522     Remember "0", feature
9523     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9524     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9526     doc.ClearSelection2 True
9527     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9528     Set feature = InsertComponent("P02a", "ring", transform, False)
9529     Remember "1", feature
9530     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9531     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9533     doc.ClearSelection2 True
9534     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9536     doc.ClearSelection2 True
9537     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9538     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9539     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9540     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
9546     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9547     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9549     doc.ClearSelection2 True
9550     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9551     Set feature = InsertComponent("P01a", "block", transform, True)
9552     Remember "0", feature
9553     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9556     doc.ClearSelection2 True
9557     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9558     Set feature = InsertComponent("P02a", "ring", transform, False)
9559     Remember "1", feature
9560     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9561     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9563     doc.ClearSelection2 True
9564     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9566     doc.ClearSelection2 True
9567     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9568     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9569     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9570     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
9576     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9579     doc.ClearSelection2 True
9580     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9581     Set feature = InsertComponent("P01a", "block", transform, True)
9582     Remember "0", feature
9583     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9586     doc.ClearSelection2 True
9587     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9588     Set feature = InsertComponent("P02a", "ring", transform, False)
9589     Remember "1", feature
9590     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9591     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9593     doc.ClearSelection2 True
9594     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9596     doc.ClearSelection2 True
9597     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9598     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9599     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9600     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
9606     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9607     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9609     doc.ClearSelection2 True
9610     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9611     Set feature = InsertComponent("P01a", "block", transform, True)
9612     Remember "0", feature
9613     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9614     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9616     doc.ClearSelection2 True
9617     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9618     Set feature = InsertComponent("P02a", "ring", transform, False)
9619     Remember "1", feature
9620     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9623     doc.ClearSelection2 True
9624     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9626     doc.ClearSelection2 True
9627     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9628     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9629     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
9630     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
9636     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9639     doc.ClearSelection2 True
9640     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9641     Set feature = InsertComponent("P01a", "block", transform, True)
9642     Remember "0", feature
9643     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9646     doc.ClearSelection2 True
9647     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9648     Set feature = InsertComponent("P02a", "ring", transform, False)
9649     Remember "1", feature
9650     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9653     doc.ClearSelection2 True
9654     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9656     doc.ClearSelection2 True
9657     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9658     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9659     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9660     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9666     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9667     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9669     doc.ClearSelection2 True
9670     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9671     Set feature = InsertComponent("P03a", "P03a", transform, True)
9672     Remember "0", feature
9673     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9676     doc.ClearSelection2 True
9677     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9678     Set feature = InsertComponent("P16a", "P16a", transform, False)
9679     Remember "1", feature
9680     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9683     doc.ClearSelection2 True
9684     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9686     doc.ClearSelection2 True
9687     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9688     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9689     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9690     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9692     doc.ClearSelection2 True
9693     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9694     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9695     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9696     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9702     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9705     doc.ClearSelection2 True
9706     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9707     Set feature = InsertComponent("P03a", "P03a", transform, True)
9708     Remember "0", feature
9709     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9712     doc.ClearSelection2 True
9713     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9714     Set feature = InsertComponent("P16a", "P16a", transform, False)
9715     Remember "1", feature
9716     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9719     doc.ClearSelection2 True
9720     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9722     doc.ClearSelection2 True
9723     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9724     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9725     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9726     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9728     doc.ClearSelection2 True
9729     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9730     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9731     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9732     Remember "2", feature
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
9744     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9747     doc.ClearSelection2 True
9748     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9749     Set feature = InsertComponent("P01a", "P01a", transform, True)
9750     Remember "0", feature
9751     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9754     doc.ClearSelection2 True
9755     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9756     Set feature = InsertComponent("P16a", "P16a", transform, False)
9757     Remember "1", feature
9758     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9761     doc.ClearSelection2 True
9762     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9763     tangentTry = 0
9764     tangentAlign = 1
9765     tangentLog = ""
9766     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9768         doc.ClearSelection2 True
9769         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9770         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9771         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9772         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9773         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9774         If tangentOk Then Exit Do
9775         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9776         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9778         doc.EditUndo2 1
9779         tangentAlign = 1 - tangentAlign
9780         tangentTry = tangentTry + 1
    Loop
9782     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9783     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9784     Remember "2", feature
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
9796     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9797     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9799     doc.ClearSelection2 True
9800     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9801     Set feature = InsertComponent("P01a", "P01a", transform, True)
9802     Remember "0", feature
9803     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9804     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9806     doc.ClearSelection2 True
9807     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9808     Set feature = InsertComponent("P16a", "P16a", transform, False)
9809     Remember "1", feature
9810     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9811     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9813     doc.ClearSelection2 True
9814     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9815     tangentTry = 0
9816     tangentAlign = 0
9817     tangentLog = ""
9818     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9820         doc.ClearSelection2 True
9821         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9822         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9823         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9824         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9825         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9826         If tangentOk Then Exit Do
9827         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9828         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9830         doc.EditUndo2 1
9831         tangentAlign = 1 - tangentAlign
9832         tangentTry = tangentTry + 1
    Loop
9834     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9835     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9836     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
9859     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9862     doc.ClearSelection2 True
9863     Set axis1 = WorldAxis(1, 0, 0)
9864     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9866     doc.ClearSelection2 True
9867     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9869     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9871     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9873     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9875     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9877     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9879     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9880     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9889     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9892     doc.ClearSelection2 True
9893     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9894     Set feature = InsertComponent("P01a", "block", transform, True)
9895     Remember "0", feature
9896     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9899     doc.ClearSelection2 True
9900     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9901     Set feature = InsertComponent("P02a", "ring", transform, False)
9902     Remember "1", feature
9903     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9906     doc.ClearSelection2 True
9907     Set axis1 = WorldAxis(1, 0, 0)
9908     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9910     doc.ClearSelection2 True
9911     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9913     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9915     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9917     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9919     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9921     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9923     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9924     Remember "2", feature
End Sub

Private Sub Build91()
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
9944     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9947     doc.ClearSelection2 True
9948     AddConfigurationState "second", Array("ring"), "master"
9949     Set feature = lastFeature
9950     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9956     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9959     doc.ClearSelection2 True
9960     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9961     Set feature = InsertComponent("P01a", "block", transform, True)
9962     Remember "0", feature
9963     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9966     doc.ClearSelection2 True
9967     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9968     Set feature = InsertComponent("P02a", "ring", transform, False)
9969     Remember "1", feature
9970     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9973     doc.ClearSelection2 True
9974     AddConfigurationState "second", Array("ring"), "second"
9975     Set feature = lastFeature
9976     Remember "2", feature
End Sub

Private Sub Build93()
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
9996     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9997     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9999     doc.ClearSelection2 True
10000     AddDisplayStateState "View1", Array("ring"), "Default"
10001     Set feature = lastFeature
10002     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
10008     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10011     doc.ClearSelection2 True
10012     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10013     Set feature = InsertComponent("P01a", "block", transform, True)
10014     Remember "0", feature
10015     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10018     doc.ClearSelection2 True
10019     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10020     Set feature = InsertComponent("P02a", "ring", transform, False)
10021     Remember "1", feature
10022     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
10023     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10025     doc.ClearSelection2 True
10026     AddDisplayStateState "View1", Array("ring"), "View1"
10027     Set feature = lastFeature
10028     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10035     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10038     doc.ClearSelection2 True
10039     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10040     Set feature = InsertComponent("P01a", "block", transform, True)
10041     Remember "0", feature
10042     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10045     doc.ClearSelection2 True
10046     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10047     Set feature = InsertComponent("P02a", "ring", transform, False)
10048     Remember "1", feature
10049     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10050     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10052     doc.ClearSelection2 True
10053     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10055     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10057     doc.GraphicsRedraw2
10058     Set feature = lastFeature
10059     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10066     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10069     doc.ClearSelection2 True
10070     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10071     Set feature = InsertComponent("P01a", "block", transform, True)
10072     Remember "0", feature
10073     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10076     doc.ClearSelection2 True
10077     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10078     Set feature = InsertComponent("P02a", "ring", transform, False)
10079     Remember "1", feature
10080     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10083     doc.ClearSelection2 True
10084     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10086     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10088     doc.GraphicsRedraw2
10089     Set feature = lastFeature
10090     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10097     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10100     doc.ClearSelection2 True
10101     StartSketch "XZ", Nothing, 0.0#
10102     p = LocalPoint(0.0#, 0.0#, 0.0#)
10103     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10104     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10106     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10107     EndEntity
10108     Require segment, "Sketch entity creation failed"
10109     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10111     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10113     doc.SketchManager.InsertSketch True
10114     Set feature = NewestFeature()
10115     Remember "axis_circle", feature
10116     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10119     doc.ClearSelection2 True
10120     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10121     Remember "curve", feature
10122     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10125     doc.ClearSelection2 True
10126     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10127     Remember "profile_plane", feature
10128     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10131     doc.ClearSelection2 True
10132     StartSketchOnFeature Ref("profile_plane")
10133     VerifyProfilePlane
10134     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10135     ProfileCentre p
10136     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10137     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10139     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10140     EndEntity
10141     Require segment, "Sketch entity creation failed"
10142     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10143     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10145     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10147     doc.SketchManager.InsertSketch True
10148     Set feature = NewestFeature()
10149     Remember "profile", feature
10150     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10153     doc.ClearSelection2 True
10154     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10156     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10157     Set feature = Ref("curve")
10158     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10160     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10161     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10168     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10171     doc.ClearSelection2 True
10172     StartSketch "XZ", Nothing, 0.0#
10173     p = LocalPoint(0.0#, 0.0#, 0.0#)
10174     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10175     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10177     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10178     EndEntity
10179     Require segment, "Sketch entity creation failed"
10180     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10182     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10184     doc.SketchManager.InsertSketch True
10185     Set feature = NewestFeature()
10186     Remember "axis_circle", feature
10187     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10188     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10190     doc.ClearSelection2 True
10191     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10192     Remember "curve", feature
10193     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10194     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10196     doc.ClearSelection2 True
10197     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10198     Remember "profile_plane", feature
10199     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10202     doc.ClearSelection2 True
10203     StartSketchOnFeature Ref("profile_plane")
10204     VerifyProfilePlane
10205     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10206     ProfileCentre p
10207     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10208     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10210     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10211     EndEntity
10212     Require segment, "Sketch entity creation failed"
10213     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10214     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10216     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10218     doc.SketchManager.InsertSketch True
10219     Set feature = NewestFeature()
10220     Remember "profile", feature
10221     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10224     doc.ClearSelection2 True
10225     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10227     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10228     Set feature = Ref("curve")
10229     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10231     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10232     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10239     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10242     doc.ClearSelection2 True
10243     StartSketch "XZ", Nothing, 0.0#
10244     p = LocalPoint(0.0#, 0.0#, 0.0#)
10245     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10246     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10248     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10249     EndEntity
10250     Require segment, "Sketch entity creation failed"
10251     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10253     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10255     doc.SketchManager.InsertSketch True
10256     Set feature = NewestFeature()
10257     Remember "axis_circle", feature
10258     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10261     doc.ClearSelection2 True
10262     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10263     Remember "curve", feature
10264     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10267     doc.ClearSelection2 True
10268     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10269     Remember "profile_plane", feature
10270     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10273     doc.ClearSelection2 True
10274     StartSketchOnFeature Ref("profile_plane")
10275     VerifyProfilePlane
10276     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10277     ProfileCentre p
10278     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10279     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10281     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10282     EndEntity
10283     Require segment, "Sketch entity creation failed"
10284     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10285     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10287     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10289     doc.SketchManager.InsertSketch True
10290     Set feature = NewestFeature()
10291     Remember "profile", feature
10292     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10293     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10295     doc.ClearSelection2 True
10296     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10298     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10299     Set feature = Ref("curve")
10300     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10302     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10303     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10310     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10313     doc.ClearSelection2 True
10314     StartSketch "XZ", Nothing, 0.0#
10315     p = LocalPoint(0.0#, 0.0#, 0.0#)
10316     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10317     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10319     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10320     EndEntity
10321     Require segment, "Sketch entity creation failed"
10322     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10324     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10326     doc.SketchManager.InsertSketch True
10327     Set feature = NewestFeature()
10328     Remember "axis_circle", feature
10329     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10332     doc.ClearSelection2 True
10333     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10334     Remember "curve", feature
10335     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10338     doc.ClearSelection2 True
10339     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10340     Remember "profile_plane", feature
10341     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10344     doc.ClearSelection2 True
10345     StartSketchOnFeature Ref("profile_plane")
10346     VerifyProfilePlane
10347     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10348     ProfileCentre p
10349     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10350     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10352     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10353     EndEntity
10354     Require segment, "Sketch entity creation failed"
10355     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10356     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10358     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10360     doc.SketchManager.InsertSketch True
10361     Set feature = NewestFeature()
10362     Remember "profile", feature
10363     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10366     doc.ClearSelection2 True
10367     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10369     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10370     Set feature = Ref("curve")
10371     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10373     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10374     Remember "4", feature
End Sub

Private Sub Build101()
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
10400     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10403     doc.ClearSelection2 True
10404     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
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
    stepLabel = currentIdentity & ": ClearSelection2"
10429     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10431     doc.SketchManager.InsertSketch True
10432     Set feature = NewestFeature()
10433     Remember "profile", feature
10434     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10437     doc.ClearSelection2 True
10438     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10440     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10441     Set feature = Ref("curve")
10442     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10444     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10445     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10452     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10453     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10455     doc.ClearSelection2 True
10456     StartSketch "XZ", Nothing, 0.0#
10457     p = LocalPoint(0.0#, 0.0#, 0.0#)
10458     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10459     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10461     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10462     EndEntity
10463     Require segment, "Sketch entity creation failed"
10464     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10466     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10468     doc.SketchManager.InsertSketch True
10469     Set feature = NewestFeature()
10470     Remember "axis_circle", feature
10471     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10474     doc.ClearSelection2 True
10475     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10476     Remember "curve", feature
10477     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10478     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10480     doc.ClearSelection2 True
10481     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10482     Remember "profile_plane", feature
10483     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10484     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10486     doc.ClearSelection2 True
10487     StartSketchOnFeature Ref("profile_plane")
10488     VerifyProfilePlane
10489     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10490     ProfileCentre p
10491     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10492     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10494     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10495     EndEntity
10496     Require segment, "Sketch entity creation failed"
10497     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10498     PierceCircle segment, Ref("curve")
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
10509     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10511     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10512     Set feature = Ref("curve")
10513     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10515     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10516     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10523     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10524     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10526     doc.ClearSelection2 True
10527     StartSketch "XZ", Nothing, 0.0#
10528     p = LocalPoint(0.0#, 0.0#, 0.0#)
10529     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10530     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10532     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10533     EndEntity
10534     Require segment, "Sketch entity creation failed"
10535     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10537     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10539     doc.SketchManager.InsertSketch True
10540     Set feature = NewestFeature()
10541     Remember "axis_circle", feature
10542     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10545     doc.ClearSelection2 True
10546     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10547     Remember "curve", feature
10548     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10549     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10551     doc.ClearSelection2 True
10552     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10553     Remember "profile_plane", feature
10554     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10557     doc.ClearSelection2 True
10558     StartSketchOnFeature Ref("profile_plane")
10559     VerifyProfilePlane
10560     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10561     ProfileCentre p
10562     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10563     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10565     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10566     EndEntity
10567     Require segment, "Sketch entity creation failed"
10568     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10569     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10571     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10573     doc.SketchManager.InsertSketch True
10574     Set feature = NewestFeature()
10575     Remember "profile", feature
10576     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10579     doc.ClearSelection2 True
10580     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10582     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10583     Set feature = Ref("curve")
10584     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10586     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10587     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10594     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10595     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10597     doc.ClearSelection2 True
10598     StartSketch "XZ", Nothing, 0.0#
10599     p = LocalPoint(0.0#, 0.0#, 0.0#)
10600     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10601     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10603     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10604     EndEntity
10605     Require segment, "Sketch entity creation failed"
10606     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10608     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10610     doc.SketchManager.InsertSketch True
10611     Set feature = NewestFeature()
10612     Remember "axis_circle", feature
10613     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10614     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10616     doc.ClearSelection2 True
10617     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10618     Remember "curve", feature
10619     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10620     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10622     doc.ClearSelection2 True
10623     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10624     Remember "profile_plane", feature
10625     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10626     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10628     doc.ClearSelection2 True
10629     StartSketchOnFeature Ref("profile_plane")
10630     VerifyProfilePlane
10631     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10632     ProfileCentre p
10633     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10634     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10636     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10637     EndEntity
10638     Require segment, "Sketch entity creation failed"
10639     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10640     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10642     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10644     doc.SketchManager.InsertSketch True
10645     Set feature = NewestFeature()
10646     Remember "profile", feature
10647     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10650     doc.ClearSelection2 True
10651     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10653     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10654     Set feature = Ref("curve")
10655     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10657     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10658     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10667     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10668     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10670     doc.ClearSelection2 True
10671     StartSketch "XZ", Nothing, 0.0#
10672     p = LocalPoint(0.0#, 0.0#, 0.0#)
10673     q = LocalPoint(0.04#, 0.0#, 0.0#)
10674     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10675     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10677     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10678     EndEntity
10679     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10681     segment.ConstructionGeometry = False
10682     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10683     p = LocalPoint(0.04#, 0.0#, 0.0#)
10684     q = LocalPoint(0.04#, 0.0#, 0.005#)
10685     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10686     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10688     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10689     EndEntity
10690     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10692     segment.ConstructionGeometry = False
10693     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10694     p = LocalPoint(0.04#, 0.0#, 0.005#)
10695     q = LocalPoint(0.005#, 0.0#, 0.005#)
10696     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10697     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10699     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10700     EndEntity
10701     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10703     segment.ConstructionGeometry = False
10704     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10705     p = LocalPoint(0.005#, 0.0#, 0.005#)
10706     q = LocalPoint(0.005#, 0.0#, 0.03#)
10707     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10708     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10710     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10711     EndEntity
10712     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10714     segment.ConstructionGeometry = False
10715     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10716     p = LocalPoint(0.005#, 0.0#, 0.03#)
10717     q = LocalPoint(0.0#, 0.0#, 0.03#)
10718     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10719     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10721     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10722     EndEntity
10723     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10725     segment.ConstructionGeometry = False
10726     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10727     p = LocalPoint(0.0#, 0.0#, 0.03#)
10728     q = LocalPoint(0.0#, 0.0#, 0.0#)
10729     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10730     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10732     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10733     EndEntity
10734     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10736     segment.ConstructionGeometry = False
10737     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10739     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10741     doc.SketchManager.InsertSketch True
10742     Set feature = NewestFeature()
10743     Remember "0", feature
10744     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10747     doc.ClearSelection2 True
10748     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10750     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10752     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10753     Remember "1", feature
10754     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10755     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10757     doc.ClearSelection2 True
10758     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10759     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10761     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10762     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10767     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10768     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10770     doc.ClearSelection2 True
10771     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10772     Set feature = doc
10773     Remember "0", feature
End Sub
