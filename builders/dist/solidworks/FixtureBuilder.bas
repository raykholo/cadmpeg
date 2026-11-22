Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.22.7 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.22.7"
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
Private Const swRefPlaneReferenceConstraint_Perpendicular As Long = 2
Private Const swRefPlaneReferenceConstraint_Coincident As Long = 4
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
Private pickView As Object
Private drawingInterface As Object
Private dimensionValue As Object
' Round 9 probe mode: the candidate approach the feature functions use now ("" outside a candidate recipe, which means the first one),
' the results.json "probes" array and "probe_kept" value of the recipe in progress, the note a candidate left, the files and the
' ShowFeatureErrorDialog state of the attempt in progress.
Private probeCandidate As String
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
134     On Error GoTo Fatal
135     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
137     Set app = Application.SldWorks
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
139     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
140         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
141             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
143             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
147     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
148     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
150     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
152     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
153     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
155     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
157     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
158     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
160     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
162     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
163     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
165     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
167     revision = app.RevisionNumber()
168     pieces = Split(revision, ".")
169     swMajor = CLng(pieces(0))
170     version = CStr(CLng(pieces(0)) + 1992)
171     build = "0"
172     If UBound(pieces) > 0 Then
173         build = pieces(1)
174         For i = 2 To UBound(pieces)
175             build = build & "-" & pieces(i)
        Next i
    End If
178     target = OUTPUT_FOLDER
179     Set fs = CreateObject("Scripting.FileSystemObject")
180     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
183         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
185         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
188     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
190     folder = fs.BuildPath(target, root)
191     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
193     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
194         attempt = attempt + 1
195         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
197         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
200     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
202     oldStep = app.GetUserPreferenceIntegerValue(78)
203     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
205     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
206     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
208     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
209     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
210     Set skipBuilt = CreateObject("Scripting.Dictionary")
211     runBuild = build
212     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
213         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
215         FindBuilt target, root, version, build
216         ResolveSkips folder
    End If
218     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
220         If skipBuilt.Exists(DesignId(i)) Then
221             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
223             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
226     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
228     Set shellApp = CreateObject("WScript.Shell")
229     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
233     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
234     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
235     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
236     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
239     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
240     On Error Resume Next
241     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
242     Resume Cleanup
Cleanup:
244     On Error Resume Next
245     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
247     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
248     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
249     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
251     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
252     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
253     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
255     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
256     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
257     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
259     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
260     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
261     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
263     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
264     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
265     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
274     On Error GoTo Failed
275     Set doc = Nothing
276     Set loadedDocs = Nothing
277     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
278     attemptErrorsSaved = False
279     started = Timer
280     identity = DesignId(index)
281     currentIdentity = identity
282     Set mitigations = CreateObject("Scripting.Dictionary")
283     Set primaryFailures = CreateObject("Scripting.Dictionary")
284     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
285     matrixLogged = False
286     drivenCount = 0
287     Set widthDimension = Nothing
288     apiInputs = "": callInputs = ""
289     stepLabel = identity & ": preflight"
290     status = "failed"
291     files = "[]"
292     currentFolder = folder
293     message = Unsupported(index)
294     If Len(message) = 0 Then message = MissingDependency(index, folder)
295     If Len(message) = 0 Then message = VersionGate(index, major)
296     If major < 26 Then message = "needs SolidWorks 2018+"
297     If Len(message) > 0 Then
298         status = "not_scripted"
299         GoTo Finished
    End If
301     If CandidateCount(index) = 0 Then
302         AttemptDesign index, folder, True
303         status = "ok"
304         files = attemptFiles
    Else
306         RunProbes index, folder, started, status, message, files
    End If
308     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
311     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
312     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
313     status = "failed"
314     files = "[]"
315     Resume Finished
Finished:
317     On Error GoTo ReportFailed
318     priorRows = resultRows
319     If Len(priorRows) > 0 Then priorRows = priorRows & ","
320     GoSub PersistRow
321     On Error GoTo CleanupFailed
322     EndEntity
323     If status <> "ok" Then
324         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
326         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
328         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
330         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
332         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
334         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
336     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
338         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
340         app.CloseDoc doc.GetTitle()
    End If
342     Set doc = Nothing
343     If Not loadedDocs Is Nothing Then
344         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
346             app.CloseDoc CStr(title)
        Next title
    End If
349     Set loadedDocs = Nothing
350     On Error GoTo ReportFailed
351     GoSub PersistRow
352     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
353     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
356     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
357     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
358     status = "failed"
359     files = "[]"
360     GoSub PersistRow
361     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
364     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
366     elapsed = Timer - started
367     If elapsed < 0 Then elapsed = elapsed + 86400#
368     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
372     If CandidateCount(index) > 0 And status <> "not_scripted" Then
373         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
375     resultRow = resultRow & "}"
376     resultRows = priorRows & resultRow
377     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
378     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
383     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
385     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
387     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
389     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
391     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
393     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
395     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
401     i = 1
402     Do While i <= Len(row)
403         c = Mid$(row, i, 1)
404         If c = "{" Then
405             depth = depth + 1
        ElseIf c = "}" Then
407             depth = depth - 1
        ElseIf c = Chr$(34) Then
409             token = ""
410             i = i + 1
411             Do While i <= Len(row)
412                 c = Mid$(row, i, 1)
413                 If c = "\" Then
414                     i = i + 1
415                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
417                     Exit Do
                Else
419                     token = token & c
                End If
421                 i = i + 1
            Loop
423             j = i + 1
424             Do While j <= Len(row) And Mid$(row, j, 1) = " "
425                 j = j + 1
            Loop
427             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
428             If isKey And token = key Then
429                 j = j + 1
430                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
431                     j = j + 1
                Loop
433                 If Mid$(row, j, 1) = Chr$(34) Then
434                     j = j + 1
435                     Do While j <= Len(row)
436                         c = Mid$(row, j, 1)
437                         If c = "\" Then
438                             j = j + 1
439                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
441                             Exit Do
                        Else
443                             JsonRowValue = JsonRowValue & c
                        End If
445                         j = j + 1
                    Loop
                End If
448                 Exit Function
            End If
        End If
451         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
459     Set fs = CreateObject("Scripting.FileSystemObject")
460     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
462     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
464         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
466             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
467                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
469                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
470                 depth = 0: inString = False
471                 For i = 1 To Len(text)
472                     c = Mid$(text, i, 1)
473                     If inString Then
474                         If c = "\" Then
475                             i = i + 1
                        ElseIf c = Chr$(34) Then
477                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
480                         inString = True
                    ElseIf c = "{" Then
482                         depth = depth + 1
483                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
485                         depth = depth - 1
486                         If depth = 0 Then
487                             row = Mid$(text, start, i - start + 1)
488                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
490                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
497     On Error GoTo 0
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
503     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
505         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
507     If found = 0 Then
508         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
509         Exit Sub
    End If
511     Do
512         changed = False
513         For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
515             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
516                 parts = Split(DependencyIds(i), ",")
517                 For k = 0 To UBound(parts)
518                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
520                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
522                         skipBuilt.Remove dependency
523                         rebuilt = rebuilt & " " & dependency
524                         found = found - 1
525                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
531     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
532     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
536     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
541     currentIdentity = identity
542     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
544     If Len(resultRows) > 0 Then resultRows = resultRows & ","
545     resultRows = resultRows & row
546     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
547     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
552     needle = """status"":" & Quote(status) & ",""error"""
553     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
561     identity = currentIdentity
562     matrixLogged = False
563     drivenCount = 0
564     Set widthDimension = Nothing
565     probeNote = ""
566     Set refs = CreateObject("Scripting.Dictionary")
567     Set components = CreateObject("Scripting.Dictionary")
568     Set stateChecks = New Collection
569     Set loadedDocs = New Collection
570     Set lastFeature = Nothing
571     If IsDrawing(index) Then
572         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
574         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
576         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
577         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
578         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
580         loadedDocs.Add model.GetTitle()
    Else
582         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
585     Set doc = app.NewDocument(template, 0, 0#, 0#)
586     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
588     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
590     attemptOldErrors = doc.ShowFeatureErrorDialog
591     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
593     doc.ShowFeatureErrorDialog = False
594     BuildDesign index
595     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
597         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
599     VerifyEquations
600     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
601     Set fs = CreateObject("Scripting.FileSystemObject")
602     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
603     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
604     attemptFiles = "[]"
605     If Not saveResult Then Exit Sub
606     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
608     SaveFile fs.BuildPath(folder, native)
609     If IsDrawing(index) Then
610         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
612         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
614         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
616         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
619     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
621         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
623         app.CloseDoc doc.GetTitle()
624         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
626         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
628     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
634     On Error GoTo Failed
635     AttemptDesign index, folder, saveResult
636     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
639     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
640     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
646     On Error GoTo Failed
647     If doc Is Nothing Then entityModeSaved = False
648     EndEntity
649     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
651         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
653         app.CloseDoc doc.GetTitle()
    End If
655     Set doc = Nothing
656     attemptErrorsSaved = False
657     If Not loadedDocs Is Nothing Then
658         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
660             app.CloseDoc CStr(title)
        Next title
    End If
663     Set loadedDocs = Nothing
664     Exit Sub
Failed:
666     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
667     Set doc = Nothing
668     Set loadedDocs = Nothing
669     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
674     Set fs = CreateObject("Scripting.FileSystemObject")
675     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
677         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
683     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
684     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
685     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
694     count = CandidateCount(index)
695     probesJson = ""
696     probeKept = ""
697     status = "failed"
698     For k = 1 To count
699         itemName = CandidateName(index, k)
700         elapsed = Timer - started
701         If elapsed < 0 Then elapsed = elapsed + 86400#
702         If kept And elapsed > PROBE_SECONDS Then
703             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
704             entry = ProbeEntry(itemName, False, failure, "")
705             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        Else
707             probeCandidate = itemName
708             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
710                 Set mitigations = CreateObject("Scripting.Dictionary")
711                 Set primaryFailures = CreateObject("Scripting.Dictionary")
712                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
714             failure = TryAttempt(index, folder, Not kept)
715             ReleaseAttempt folder
716             probeCandidate = ""
717             If Len(failure) = 0 Then
718                 entry = ProbeEntry(itemName, True, "", probeNote)
719                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
720                 If Not kept Then
721                     kept = True
722                     probeKept = Left$(itemName, 60)
723                     files = attemptFiles
724                     Set keptMitigations = mitigations
725                     Set keptPrimary = primaryFailures
726                     Set keptFallback = fallbackSuccesses
                End If
            Else
729                 entry = ProbeEntry(itemName, False, failure, "")
730                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
731                 If Len(summary) > 0 Then summary = summary & " | "
732                 summary = summary & itemName & ": " & failure
733                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
736         If k <= 20 Then
737             If Len(probesJson) > 0 Then probesJson = probesJson & ","
738             probesJson = probesJson & entry
        End If
    Next k
741     If kept Then
742         status = "ok"
743         Set mitigations = keptMitigations
744         Set primaryFailures = keptPrimary
745         Set fallbackSuccesses = keptFallback
    Else
747         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
754     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
755     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
760     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
762     TryTopologySelect = topology.Select4(appendSelection, data)
763     Exit Function
Failed:
765     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
770     If swMajor < 34 And Not always Then Exit Sub
771     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
772     mitigations(itemName) = mitigations(itemName) + 1
773     If primaryFailed Then
774         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
775         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
776         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
782     For Each itemName In mitigations.Keys
783         If Len(entries) > 0 Then entries = entries & " "
784         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
785         If primaryFailures.Exists(itemName) Then
786             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
789     If Len(entries) = 0 Then entries = "none"
790     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
795     For Each itemName In mitigations.Keys
796         If Len(entries) > 0 Then entries = entries & ","
797         counts = "{""count"":" & CStr(mitigations(itemName))
798         If primaryFailures.Exists(itemName) Then
799             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
801         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
803     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
808     channel = FreeFile
809     Open folder & "\FixtureBuilder.log" For Append As #channel
810     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
813     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
818     Set fs = CreateObject("Scripting.FileSystemObject")
819     If Len(tried) > 0 Then tried = tried & "; "
820     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
822     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
829     Set fs = CreateObject("Scripting.FileSystemObject")
830     Select Case kind
        Case "part"
832             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
834             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
836             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
838     If Len(override) > 0 Then
839         candidate = TryTemplate(override, tried)
840         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
843     defaultTemplate = app.GetUserPreferenceStringValue(preference)
844     If Len(defaultTemplate) > 0 Then
845         candidate = TryTemplate(defaultTemplate, tried)
846         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
849     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
851     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
853     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
855     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
857     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
859     extension = fs.GetExtensionName(filename)
860     For Each folder In Split(folders, ";")
861         folder = Trim$(CStr(folder))
862         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
864             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
865             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
867             match = fs.BuildPath(folder, "*." & extension)
868             If Len(tried) > 0 Then tried = tried & "; "
869             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
871             If fs.FolderExists(folder) Then
872                 match = Dir$(match)
873                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
875                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
876                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
877                     match = Dir$()
                Loop
            End If
        End If
    Next folder
882     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
886     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
892     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
893     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
899     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
901     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
903     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
905     Set manager = doc.Extension.CustomPropertyManager("")
906     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
908         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
910         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
913     configs = doc.GetConfigurationNames()
914     If Not IsEmpty(configs) Then
915         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
917             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
918             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
920                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
922                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
930     text = Replace(text, "\", "\\")
931     text = Replace(text, Chr$(34), "\" & Chr$(34))
932     text = Replace(text, vbCr, "\r")
933     text = Replace(text, vbLf, "\n")
934     text = Replace(text, vbTab, "\t")
935     For code = 0 To 31
936         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
938     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
943     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
944     Set regex = CreateObject("VBScript.RegExp")
945     regex.Global = True
946     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
947     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
952     Set stream = CreateObject("ADODB.Stream")
953     stream.Type = 2
954     stream.Charset = "utf-8"
955     stream.Open
956     stream.WriteText text
957     stream.Position = 0
958     stream.Type = 1
959     stream.Position = 3
960     Set binaryStream = CreateObject("ADODB.Stream")
961     binaryStream.Type = 1
962     binaryStream.Open
963     stream.CopyTo binaryStream
964     binaryStream.SaveToFile path, 2
965     binaryStream.Close
966     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
970     If itemName = "last" Then
971         Set Ref = lastFeature
    Else
973         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
978     Require feature, "Feature API returned no feature"
979     Set lastFeature = feature
980     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
982     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
986     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
990     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
996     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
998     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1000     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1003     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1005     If TypeOf entity Is SldWorks.SketchSegment Then
1006         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1008         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1010         Set topology = entity
1011         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1015             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1016             selected = TryTopologySelect(topology, appendSelection, data)
1017             afterSelect = before
1018             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1020                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1021                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1022                 If Select4Grew(appendSelection, before, afterSelect) Then
1023                     RecordMitigation "select4-false-but-selected", True
1024                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1025                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1030             selected = topology.Select4(appendSelection, data)
        End If
1032         If Not selected Then
1033             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
1034             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1036             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1037                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1039             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1047     If appendSelection Then
1048         Select4Grew = (after = before + 1)
    Else
1050         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1059     If Not appendSelection Then Exit Function
1060     RecordMitigation "multiselect2-append-count", True
1061     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1062     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1063     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1064     If after <> before + 1 Then Exit Function
1065     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1066     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1072     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1073     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1074     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1075     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1082     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1084     bodies = PartDocument(doc).GetBodies2(0, False)
1085     If Not IsEmpty(bodies) Then
1086         For Each body In bodies
1087             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1089                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1092                 entities = body.GetEdges()
            End If
1094             If Not IsEmpty(entities) Then
1095                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1097                     closeFlag = entity.GetClosestPointOn(x, y, z)
1098                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1099                     matches = False
1100                     If distance <= 0.0000001 ^ 2 Then
1101                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1103                             normal = entity.Normal
1104                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1107                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1109                             tangent = curve.Evaluate2(closeFlag(3), 1)
1110                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1111                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1114                     If matches Then
1115                         count = count + 1
1116                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1122     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1128     doc.ClearSelection2 True
1129     If Not face Is Nothing Then
1130         sketchPlane = "face"
1131         Pick face, False, 0
    Else
1133         sketchPlane = plane
1134         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1136         Set feature = doc.FirstFeature()
1137         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1139             If feature.GetTypeName2() = "RefPlane" Then
1140                 If count = wanted Then Exit Do
1141                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1144             Set feature = feature.GetNextFeature()
        Loop
1146         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1148         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1149         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1151             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1152             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1154             doc.ClearSelection2 True
1155             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1157             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1161     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1163     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1168     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1170     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1171     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1172     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1174     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1176     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1177     Require active, "Assembly activation failed"
1178     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1180     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1181     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1183     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1184     Set components(itemName) = component
1185     Ground component, grounded
1186     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1191     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1193     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1194     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1196         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1199         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1205     Set assemblyDoc = doc
1206     On Error GoTo Failed
1207     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1209     Set doc = component.GetModelDoc2()
1210     Require doc, "Component model is not loaded"
1211     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1212     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1214     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1215     Require ComponentGeom, "Component entity mapping failed"
1216     Exit Function
Failed:
1218     message = "(line " & CStr(Erl) & "): " & Err.Description
1219     Set doc = assemblyDoc
1220     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1228     If Left$(probeCandidate, 4) <> "face" Then
1229         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1230         Exit Function
    End If
1232     Set assemblyDoc = doc
1233     On Error GoTo Failed
1234     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1236     Set doc = component.GetModelDoc2()
1237     Require doc, "Component model is not loaded"
1238     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1239     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1241     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1243     faces = edge.GetTwoAdjacentFaces2()
1244     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1245     For i = LBound(faces) To UBound(faces)
1246         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1248         normal = face.Normal
1249         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1251         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1252             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1253             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1255                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1256                 Exit For
            End If
        End If
    Next i
1260     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1261     Exit Function
Failed:
1263     message = "(line " & CStr(Erl) & "): " & Err.Description
1264     Set doc = assemblyDoc
1265     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1270     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1274     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1280     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1281     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1285         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1287         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1288         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1289         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1290         upper = 0#
1291         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1293         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1294         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1297     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1298     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1308     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1310     bodies = PartDocument(doc).GetBodies2(0, False)
1311     If Not IsEmpty(bodies) Then
1312         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1314             entities = body.GetFaces()
1315             If Not IsEmpty(entities) Then
1316                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1318                     closeFlag = entity.GetClosestPointOn(x, y, z)
1319                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1321                         Set surface = entity.GetSurface()
1322                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1324                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1326                                 params = surface.CylinderParams
1327                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1328                                 If length > 0 Then
1329                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1330                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1331                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1332                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1333                                     If size > 0.000000001 Then
1334                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1335                                             count = count + 1
1336                                             Set CylinderFace = entity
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
1347     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1352     Set assemblyDoc = doc
1353     On Error GoTo Failed
1354     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1356     Set doc = component.GetModelDoc2()
1357     Require doc, "Component model is not loaded"
1358     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1359     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1361     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1362     Require ComponentCylinderGeom, "Component entity mapping failed"
1363     Exit Function
Failed:
1365     message = "(line " & CStr(Erl) & "): " & Err.Description
1366     Set doc = assemblyDoc
1367     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1376     box = component.GetBox(False, False)
1377     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1378     If nx <> 0 Then
1379         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1381         index = 1: sign = ny: plane = py
    Else
1383         index = 2: sign = nz: plane = pz
    End If
1385     a = sign * (box(index) - plane)
1386     b = sign * (box(index + 3) - plane)
1387     low = a: high = b
1388     If b < a Then
1389         low = b: high = a
    End If
1391     centre = (low + high) / 2
1392     If wantOutside Then
1393         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1395         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1397     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1404     Set surface = entity.GetSurface()
1405     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1407     params = surface.CylinderParams
1408     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1409     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1414     For Each item In values
1415         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1421     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1423     For Each key In components.Keys
1424         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1426         map(CStr(key)) = CStr(component.Name2)
    Next key
1428     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1439     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1440         RecordMitigation "showconfiguration-already-active", False, True
1441         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1444     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1446     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1447     If nowActive = configName Then
1448         If Not shown Then
1449             RecordMitigation "showconfiguration-false-but-active", True, True
1450             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1452         Exit Sub
    End If
1454     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1463     Set configManager = doc.ConfigurationManager
1464     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1466     existing = doc.GetConfigurationNames()
1467     If Not IsEmpty(existing) Then
1468         For Each item In existing
1469             If Len(names) > 0 Then names = names & ", "
1470             names = names & CStr(item)
1471             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1475     Set config = configManager.ActiveConfiguration
1476     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1478     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1481     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1482     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1484     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1486     If config.Name <> configName Then
1487         RecordMitigation "configuration-activate-after-add", True, True
1488         ActivateConfiguration doc, configName, "the new configuration"
1489         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1491     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1494         instance = CStr(components(CStr(item)).Name2)
1495         statuses = ""
1496         For attempt = 0 To 1
1497             If attempt = 1 Then
1498                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1500                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1503             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1505             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1506             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1507             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1509             status = component.SetSuppression2(0)
1510             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1511             If status = swSuppressionChangeOk Then
1512                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1513                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1514                 Exit For
            End If
        Next attempt
1517         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1519     wanted = master
1520     If requestedActive <> "master" Then wanted = configName
1521     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1523     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1525     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1526     Set entry = CreateObject("Scripting.Dictionary")
1527     entry("kind") = "configuration"
1528     entry("master") = master
1529     entry("name") = configName
1530     entry("active") = wanted
1531     entry("targets") = targets
1532     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1534     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1542     Set configManager = doc.ConfigurationManager
1543     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1545     Set config = configManager.ActiveConfiguration
1546     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1548     states = config.GetDisplayStates()
1549     If Not IsEmpty(states) Then
1550         For Each item In states
1551             If Len(names) > 0 Then names = names & ", "
1552             names = names & CStr(item)
1553             defaultState = CStr(item)
1554             count = count + 1
        Next item
    End If
1557     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1558     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1560     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1562     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1563     For Each item In targets
1564         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1566         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1568         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1570             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1572             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1574             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1575             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1578     wanted = defaultState
1579     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1581     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1582     Set entry = CreateObject("Scripting.Dictionary")
1583     entry("kind") = "display_state"
1584     entry("default") = defaultState
1585     entry("name") = stateName
1586     entry("active") = wanted
1587     entry("targets") = targets
1588     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1590     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1595     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1597     everyComponent = AssemblyDocument(model).GetComponents(True)
1598     If Not IsEmpty(everyComponent) Then
1599         For Each item In everyComponent
1600             Set component = item
    stepLabel = currentIdentity & ": Name2"
1602             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1605     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1613     existing = model.GetConfigurationNames()
1614     For Each item In existing
1615         If Len(names) > 0 Then names = names & ", "
1616         names = names & CStr(item)
1617         count = count + 1
1618         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1620     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1622     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1624     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1626     active = config.Name
1627     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1628     Set instanceMap = entry("components")
1629     For Each item In existing
1630         ActivateConfiguration model, CStr(item), "saved configuration"
1631         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1633         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1635             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1636             Set component = parts(CStr(instanceMap(label)))
1637             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1639             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1642     ActivateConfiguration model, active, "saved configuration (reactivating)"
1643     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1648     Set parts = SavedComponents(model)
1649     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1651     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1653         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1654         Set component = parts(CStr(instanceMap(label)))
1655         expected = swComponentVisible
1656         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1658         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1666     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1668     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1670     states = config.GetDisplayStates()
1671     For Each item In states
1672         If Len(names) > 0 Then names = names & ", "
1673         names = names & CStr(item)
1674         count = count + 1
1675         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1677     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1679     CheckVisibility model, entry, CStr(entry("active"))
1680     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1682         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1683         CheckVisibility model, entry, CStr(item)
    Next item
1685     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1692     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1693     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1694     Require model, "The saved assembly could not be reopened to read its states back"
1695     On Error GoTo Failed
1696     For Each entry In stateChecks
1697         If Len(report) > 0 Then report = report & "; "
1698         If CStr(entry("kind")) = "configuration" Then
1699             report = report & ReadBackConfiguration(model, entry)
        Else
1701             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1705     app.CloseDoc model.GetTitle()
1706     CheckSavedStates = "saved file read back: " & report
1707     Exit Function
Failed:
1709     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1711     app.CloseDoc model.GetTitle()
1712     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1717     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1719     Set feature = doc.FirstFeature()
1720     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1722         If feature.GetTypeName2() = "RefPlane" Then
1723             If count = wanted Then Exit Do
1724             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1727         Set feature = feature.GetNextFeature()
    Loop
1729     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1731     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1733     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1734     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1736         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1737         Require feature, "Reference plane failed"
1738         Set feature = NewestFeature()
    End If
1740     Require feature, "Reference plane failed"
1741     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1747     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1749     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1751     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1752     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1754     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1756     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1758     doc.ClearSelection2 True
1759     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1761     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1762     Set WorldAxis = NewestFeature()
1763     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1769     Set vertex = edge.GetStartVertex()
1770     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1772     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1774     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1775     For i = 0 To 1
1776         Set vertex = vertices(i)
1777         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1779         point = vertex.GetPoint()
1780         If PointDistance(point, startPoint) <= 0.0000001 Then
1781             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1783             radii(i) = endRadius
        Else
1785             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1788     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1789     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1793     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1799     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1800     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1802     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1807     ReDim result(LBound(values) To UBound(values))
1808     For i = LBound(values) To UBound(values)
1809         result(i) = CDbl(values(i))
    Next i
1811     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1816     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1818     Set point = app.GetMathUtility().CreatePoint(coordinates)
1819     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1821     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1823     Set point = point.MultiplyTransform(sketchTransform)
1824     Require point, "Math point transform failed"
1825     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1828         values = point.ArrayData
1829         RecordMitigation "arraydata-copy-always"
1830         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1831             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1833             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1837         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1848     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1849     matrix = TransformValues(sketchTransform)
1850     If Not MatrixUsable(matrix) Then Exit Function
1851     localValues = MatrixPoint(matrix, x, y, z)
1852     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1853     RecordMitigation "localpoint-arraydata-mismatch"
1854     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1857     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1866     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1867     If planar Then
1868         mapped = PlaneMap(x, y, z)
1869         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1870             RecoverLocalPoint = mapped
1871             Exit Function
        End If
    End If
1874     RecordMitigation "localpoint-zero-detected"
1875     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1876     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1877     If Not matrixLogged Then
1878         If IsArray(matrix) Then
1879             note = note & " matrix=" & NumberList(matrix)
        Else
1881             note = note & " matrix=unavailable"
        End If
1883         matrixLogged = True
    End If
1885     If MatrixUsable(matrix) Then
1886         localValues = MatrixPoint(matrix, x, y, z)
1887         If planar Then
1888             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1889                 RecordMitigation "localpoint-matrix-mismatch"
1890                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1891                 localValues = Empty
            End If
        End If
1894         If IsArray(localValues) Then
1895             RecordMitigation "localpoint-matrix"
1896             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1897             RecoverLocalPoint = localValues
1898             Exit Function
        End If
    End If
1901     If planar Then
1902         RecordMitigation "localpoint-planemap"
1903         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1904         RecoverLocalPoint = mapped
1905         Exit Function
    End If
1907     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1908     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1914     On Error GoTo Failed
1915     TransformValues = sketchTransform.ArrayData
1916     Exit Function
Failed:
1918     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1924     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1934     If Not IsArray(matrix) Then Exit Function
1935     first = LBound(matrix)
1936     If UBound(matrix) - first < 12 Then Exit Function
1937     For i = 0 To 12
1938         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1940     For i = 0 To 2
1941         For j = 0 To 2
1942             dot = 0#
1943             For k = 0 To 2
1944                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1946             expected = 0#
1947             If i = j Then expected = 1#
1948             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1951     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1957     first = LBound(matrix)
1958     scaleFactor = CDbl(matrix(first + 12))
1959     For j = 0 To 2
1960         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1962     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1967     For i = LBound(values) To UBound(values)
1968         If i > LBound(values) Then text = text & ","
1969         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1971     NumberList = text
End Function

Private Sub BeginEntity()
1975     If swMajor < 34 Then Exit Sub
1976     oldAddToDB = doc.SketchManager.AddToDB
1977     entityModeSaved = True
1978     doc.SketchManager.AddToDB = True
1979     RecordMitigation "addtodb-always"
1980     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1984     If Not entityModeSaved Then Exit Sub
1985     doc.SketchManager.AddToDB = oldAddToDB
1986     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1992     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1994     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1996     Set display = doc.AddDimension2(x, y, z)
1997     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1999     Set value = display.GetDimension2(0)
2000     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2002     value.SystemValue = size
2003     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2010     Set equations = doc.GetEquationMgr()
2011     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2013     index = equations.Add2(equations.GetCount(), text, True)
2014     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2020     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2022     text = """" & target.FullName & """ = " & rightSide
2023     AddEquation text
2024     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2025     Set drivenDimensions(drivenCount) = target
2026     drivenExpected(drivenCount) = expected
2027     drivenLabels(drivenCount) = label & ": " & text
2028     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2033     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2035         measured = drivenDimensions(i).SystemValue
2036         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2044     Set feature = doc.FeatureByPositionReverse(0)
2045     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2047         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2049     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2055     Set feature = doc.FirstFeature()
2056     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2058         If feature.GetTypeName2() = wanted Then
2059             Set FindFeature = feature
2060             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2063         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2069     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2070     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
2076     bodies = SolidBodies()
2077     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2079         properties = body.GetMassProperties(1#)
2080         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2082     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2089     direction(axisIndex) = side
2090     bodies = SolidBodies()
2091     first = True
2092     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2094         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2095         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2100         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2101         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2107     measured = MeasuredVolume()
2108     tolerance = 0.0001 * Abs(expected)
2109     If tolerance < 0.05 Then tolerance = 0.05
2110     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2111     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2116     measured = MeasuredExtreme(axisIndex, side)
2117     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2118     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2119     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2124     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2125     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2126     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2131     Set feature = FindFeature("SheetMetal")
2132     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2134     Set sheetData = feature.GetDefinition()
2135     Require sheetData, "Sheet-Metal feature data unavailable"
2136     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2141             Set allowance = sheetData.GetCustomBendAllowance()
2142             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2144             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2146             measured = allowance.KFactor
    End Select
2148     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2149     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2153     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2154     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2160     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2162         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2163         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2165         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2167         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2170     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2172     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2173     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2183     baseRoute = ""
2184     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2185     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2186     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2188     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2189     If Not feature Is Nothing Then
2190         baseRoute = "insert"
2191         Set BaseFlangeFeature = feature
2192         Exit Function
    End If
2194     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2198     RecordMitigation "baseflange-doc-example", True, True
2199     PrepareBaseFlange profileFeature, kFactor, False
2200     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2202     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2203     If Not feature Is Nothing Then
2204         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2206         Set sheet = FindFeature("SheetMetal")
2207         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2209         Set sheetData = sheet.GetDefinition()
2210         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2212         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2214         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2216         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2218         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2220         sheetData.ReleaseSelectionAccess
2221         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2222         baseRoute = "insert"
2223         Set BaseFlangeFeature = feature
2224         Exit Function
    End If
2226     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2228     RecordMitigation "baseflange-featuredata", True, True
2229     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2230     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2232     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2233     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2235     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2237     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2240     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2242         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2244         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2247         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2250     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2252     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2254     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2256     Set feature = doc.FeatureManager.CreateFeature(baseData)
2257     If Not feature Is Nothing Then
2258         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2259         baseRoute = "featuredata"
2260         Set BaseFlangeFeature = feature
2261         Exit Function
    End If
2263     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2264     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2270     Set flange = FindFeature("SMBaseFlange")
2271     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2273     Set baseFlangeData = flange.GetDefinition()
2274     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2276     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2277     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2279         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2281         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2284         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2286         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2289     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2291     baseFlangeData.ReleaseSelectionAccess
2292     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2293     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2298     near = MeasuredExtreme(axisIndex, -side)
2299     far = MeasuredExtreme(axisIndex, side)
2300     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2301         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2303         BaseFlangeSide = "wrong"
    Else
2305         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2310     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2315     doc.EditUndo2 1
2316     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2325     Set profileFeature = lastFeature
2326     Require profileFeature, "Base flange profileFeature sketch missing"
2327     origin = planeOffset * 1000#
2328     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2330     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2331     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2332     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2333     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2335         RecordMitigation "baseflange-thicken-reverse", True, True
2336         BaseFlangeUndo
2337         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2338         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2339         If verdict = "ok" Then
2340             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2342             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2345             RecordMitigation "baseflange-reverse-direction", True, True
2346             BaseFlangeUndo
2347             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2348             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2349             If verdict = "ok" Then
2350                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2352                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2355                 RecordMitigation "baseflange-modify-reverse", True, True
2356                 BaseFlangeUndo
2357                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2358                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2359                 For Each member In Array("ReverseThickness", "ReverseDirection")
2360                     If verdict = "ok" Then Exit For
2361                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2362                     FlipBuiltBaseFlange CStr(member), tried
2363                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2364                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2365                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2366                         FlipBuiltBaseFlange CStr(member), tried
2367                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2370                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2371                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2375     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2376     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2385     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2387     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2388     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2390     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2392     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2394     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2396     Set profileSketch = doc.SketchManager.ActiveSketch
2397     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2399     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2400     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2401     If IsArray(spanStart) Then
2402         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2403         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2404         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2408         doc.ClearSelection2 True
2409         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2411         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2413         segments = profileSketch.GetSketchSegments()
2414         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2415         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2417         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2419         Set endPoint = profileLine.GetEndPoint2()
2420         Require startPoint, "Converted flange edge has no start point"
2421         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2423         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2425         pb = Array(endPoint.X, endPoint.Y, 0#)
2426         count = 4
    End If
2428     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2429     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2430     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2431     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2432     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2433     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2434     For i = 0 To count - 2
2435         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2436         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2438         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2439         EndEntity
2440         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2443     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2445     doc.SketchManager.InsertSketch True
2446     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2450     Set flangeEdges(0) = edge
2451     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2452     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2460     ReDim edges(count - 1)
2461     ReDim sketches(count - 1)
2462     For i = 0 To count - 1
2463         Set edges(i) = flangeEdges(i)
2464         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2467     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2468     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2469     edgeList = edges
2470     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2472     result = flangeData.AddEdges(edgeList, sketchList)
2473     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2475     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2477     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2479     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2481     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2483     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2485     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2487     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2489     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2491     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2493     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2494     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2496         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2498         flangeData.UseReliefRatio = (reliefMode = 1)
2499         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2501             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2504             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2506             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2510     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2511     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2513     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2514     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2516     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2517     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2518         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2520     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2526     If reliefType = swCornerCircularRelief Then
2527         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2529         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2531         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2533         kept = cornerItem.SlotLength
    Else
2535         Exit Sub
    End If
2537     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2544     lengthMode = probeCandidate
2545     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2546     MultiEdgeLength = height
2547     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2548     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2549     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2559     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2561     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2563     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2564     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2566     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2568     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2569     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2573         RecordMitigation "corner-relief-body-scope", True, True
2574         bodyList = SolidBodies()
2575         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2576         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2578         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2580         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2581         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2582         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2583         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2585         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2586         If reliefError = swCornerReliefError_InvalidBody Then
2587             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2589             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2590             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2592             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2594         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2596     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2597     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2598     For index = LBound(corners) To UBound(corners)
2599         Set cornerItem = corners(index)
2600         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2602             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2604             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2606             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2611     For index = LBound(corners) To UBound(corners)
2612         Set cornerItem = corners(index)
2613         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2616     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2617     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2618     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2628     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2630     b = edge.GetEndVertex().GetPoint()
2631     length = PointDistance(a, b)
2632     If kind = "width" Then
2633         If PointDistance(corner, b) < 0.000000001 Then
2634             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2636             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2638         startAt = firstValue: endAt = firstValue + secondValue
    Else
2640         k = 0
2641         For i = 1 To 2
2642             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2644         If b(k) < a(k) Then
2645             swap = a: a = b: b = swap
        End If
2647         startAt = firstValue: endAt = length - secondValue
    End If
2649     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2650     For i = 0 To 2
2651         unit(i) = (b(i) - a(i)) / length
2652         startPoint(i) = a(i) + unit(i) * startAt
2653         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2655     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2662     first = LBound(matrix)
2663     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2664     length = Sqr(du * du + dv * dv)
2665     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2666     nu = -dv / length: nv = du / length
2667     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2668     If component * side < 0 Then
2669         nu = -nu: nv = -nv: component = -component
    End If
2671     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2672     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The side of the hem is information, not a verdict: a hem rolls over the edge, so the + extreme along the hem axis rises
    ' by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse values). The one thing that does prove a wrong
    ' fold: a hem requested toward + the axis that left that extreme alone.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
2682     candidate = probeCandidate
2683     If Len(candidate) = 0 Then candidate = "reverse-false"
2684     reverseSide = (Right$(candidate, 12) = "reverse-true")
2685     before = MeasuredExtreme(hemAxis, 1)
2686     target(0) = x: target(1) = y: target(2) = z
2687     If Left$(candidate, 15) = "edge-other-face" Then
2688         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2691     doc.ClearSelection2 True
2692     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2693     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2695     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2696     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2698     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2699     after = MeasuredExtreme(hemAxis, 1)
2700     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-")
2701     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side (information): " & noteText & "; " & callInputs
2702     If hemSide > 0 And Not (after > before + 0.001) Then Err.Raise 5, , "Hem requested toward + the axis did not raise the " & Mid$("XYZ", hemAxis + 1, 1) & "+ extreme (" & noteText & "): " & callInputs
2703     probeNote = noteText
2704     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2709     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2710     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2711         RecordMitigation "hem-edge-at-flange-top", False, True
2712         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2717     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2727     matrix = view.ModelToViewTransform.ArrayData
2728     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2729     first = LBound(matrix)
2730     For i = 0 To 5
2731         ones = 0
2732         zeros = 0
2733         For j = 0 To 2
2734             If i < 3 Then
2735                 value = CDbl(matrix(first + 3 * i + j))
            Else
2737                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2739             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2740             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2742         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2744     For i = 0 To 2
2745         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2752     first = LBound(matrix)
2753     For j = 0 To 2
2754         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2756     For i = 0 To 2
2757         For j = 0 To 2
2758             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2761     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2765     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2773     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2778     For i = 0 To 2
2779         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2781     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2787     stored = record(key)
2788     If convert = 0 Then
2789         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2791         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2802     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2804     matrix = view.ModelToViewTransform.ArrayData
2805     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2807     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2808     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2809     Set found = New Collection
2810     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2812         Set curve = entity.GetCurve()
2813         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2815             If curve.IsLine() Then
2816                 Set record = CreateObject("Scripting.Dictionary")
2817                 record("kind") = "line"
2818                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2820                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2822                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2824                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2827                 parameters = curve.CircleParams
2828                 Set record = CreateObject("Scripting.Dictionary")
2829                 record("kind") = "circle"
2830                 Set record("entity") = entity
2831                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2833                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2838     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2839     chosen = -1
2840     For convert = 0 To 1
2841         ok = True
2842         For Each record In found
2843             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2844             If record("kind") = "line" Then
2845                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2848         If ok Then
2849             chosen = convert
2850             Exit For
        End If
    Next convert
2853     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2854     spaceName = IIf(chosen = 0, "model", "view")
2855     For Each record In found
2856         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2857         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2859     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2865     For Each record In records
2866         If record("kind") = "line" Then
2867             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2868                 Set PlanSingle = record
2869                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2878     For Each record In records
2879         If record("kind") = "circle" Then
2880             If NearFlat(record("a"), point) Then
2881                 Set PlanReference = record
2882                 Exit Function
            End If
        End If
    Next record
2886     For Each record In records
2887         If record("kind") = "line" Then
2888             a = record("a")
2889             b = record("b")
2890             runX = b(0) - a(0)
2891             runY = b(1) - a(1)
2892             size = Sqr(runX * runX + runY * runY)
2893             If size > 0.000000001 Then
2894                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2895                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2896                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2897                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2898                         Set PlanReference = record
2899                         Exit Function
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
2911     dx = second(0) - first(0)
2912     dy = second(1) - first(1)
2913     length = Sqr(dx * dx + dy * dy)
2914     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2915     Set lineRecord = PlanSingle(records, first, second)
2916     If Not lineRecord Is Nothing Then
2917         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2919         DimensionPlan.Add lineRecord
2920         Exit Function
    End If
2922     Set one = PlanReference(records, first, dx / length, dy / length)
2923     Set two = PlanReference(records, second, dx / length, dy / length)
2924     If one Is Nothing Or two Is Nothing Then Exit Function
2925     If one Is two Then Exit Function
2926     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2928     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2930     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2934     On Error GoTo Failed
2935     Pick entity, appendSelection, 0
2936     TryPick = True
2937     Exit Function
Failed:
2939     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2946     doc.ClearSelection2 True
2947     If source Is Nothing Then
2948         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2950         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2953         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2955         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2957         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2959     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2961     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2963     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2964         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2966         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2968         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2970         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2971         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2973     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2979     For Each record In plan
2980         If Len(kinds) > 0 Then kinds = kinds & "+"
2981         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
2984     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
2986     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2988     doc.ClearSelection2 True
2989     Set pickView = view
2990     i = 0
2991     For Each record In plan
2992         If Not TryPick(record("entity"), i > 0) Then
2993             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
2995             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2996             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2998         i = i + 1
    Next record
3000     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3002     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3004     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3006     Set display = doc.AddDimension2(textX, textY, 0#)
3007     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3009     Set dimensionValue = display.GetDimension2(0)
3010     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3012     measured = dimensionValue.SystemValue / 0.001
3013     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3015     doc.ClearSelection2 True
3016     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3022     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3024     Set view = drawingInterface.GetFirstView()
3025     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3027         Set display = view.GetFirstDisplayDimension5()
3028         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3030             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3031             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3033             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3035             If seen.Exists(key) Then
3036                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3039                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3042             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3045         Set view = view.GetNextView()
    Loop
3047     For i = LBound(expected) To UBound(expected)
3048         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3050         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3051         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3053             seen.Remove key
        Else
3055             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3059     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3060     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3071     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3073     Set sheetObject = drawingInterface.GetCurrentSheet()
3074     Require sheetObject, "The new drawing has no current sheet"
3075     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3077     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3078     labels = Array("base", "vertical", "beside")
3079     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3080     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3081     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3082     For k = 0 To 2
3083         Set activeView = views(k)
3084         axes(k) = ViewDrop(activeView)
3085         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3087         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3089     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3090     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3091     ReDim expected(UBound(dims))
3092     For index = 0 To UBound(dims)
3093         dimensionItem = dims(index)
3094         expected(index) = CDbl(dimensionItem(0))
3095         chosenView = -1
3096         For k = 0 To 2
3097             If Not cacheDone(k) Then
3098                 Set activeView = views(k)
3099                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3100                 cacheDone(k) = True
            End If
3102             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3103             If Not plan Is Nothing Then
3104                 chosenView = k
3105                 Exit For
            End If
        Next k
3108         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3109         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3111         outline = activeView.GetOutline()
3112         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3113         text = ""
    stepLabel = currentIdentity & ": Count"
3115         For k = 0 To plan.Count - 1
3116             If k > 0 Then text = text & " + "
3117             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3120         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3122     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3129     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3131     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3132     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3134     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3135     If Err.Number = 0 Then SaveFile path
3136     failureNumber = Err.Number
3137     failure = Err.Description
3138     failingStep = stepLabel
3139     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3141     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3142     stepLabel = failingStep
3143     On Error GoTo 0
3144     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3145     stepLabel = currentIdentity & ": DXF file check"
3146     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3148     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3150     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3152     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3157     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3158     Set BreakCornerFeature = NewestFeature()
3159     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3161     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3167     Set FoldedFlatPattern = FindFeature("FlatPattern")
3168     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3170     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3171     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3172     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3184     along = distance: across = distance * Tan(angle)
3185     If wantFlipped Then
3186         wanted = across: other = along
    Else
3188         wanted = along: other = across
    End If
3190     flipBit = wantFlipped
3191     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3193         doc.ClearSelection2 True
3194         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3195         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3197         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3198         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3199         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3201         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3202         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3203         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3204         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3205         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3207         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3209         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3211         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3212         flipBit = Not flipBit
    Next attempt
3214     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3215     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3222     RecordMitigation "fillet3-variable-doc-example", True, True
3223     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3225     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3227         doc.ClearSelection2 True
3228         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3231     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3232     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3243     RecordMitigation "fillet-variable-featuredata", True, True
3244     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3245     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3246     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3248     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3250     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3251     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3253     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3254     Set edgeArray(0) = edge
3255     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3257     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3259     count = filletData.FilletItemsCount
3260     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3262         RecordMitigation "fillet-variable-access-selections", True, True
3263         firstCount = count
3264         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3265         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3267         accessed = filletData.AccessSelections(doc, Nothing)
3268         failureNumber = Err.Number
3269         failure = Err.Description
3270         Err.Clear
3271         On Error GoTo 0
3272         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3276             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3277             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3279         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3281         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3283         count = filletData.FilletItemsCount
3284         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3286             If accessed Then filletData.ReleaseSelectionAccess
3287             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3289         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3292     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3294     Set ends(1) = edge.GetEndVertex()
3295     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3297         Set filletItem = filletData.GetFilletItemAtIndex(index)
3298         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3299         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3301         point = filletItem.GetPoint()
3302         failure = Err.Description
3303         If Err.Number <> 0 Then point = Empty
3304         Err.Clear
3305         On Error GoTo 0
3306         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3307         matched = -1
3308         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3310             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3312         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3313         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3314         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3316         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3319     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3321     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3322     If VariableFilletFeatureData Is Nothing Then
3323         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3325         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
3330     If value Then
3331         YesNo = "True"
    Else
3333         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3342     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3344     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3346     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3347     If selected Or after = before + 1 Then
3348         If Not selected Then
3349             RecordMitigation "feature-select2-false-but-selected", True, True
3350             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3352         Exit Sub
    End If
3354     If Len(byNameType) > 0 Then
3355         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3357         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3359         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3360             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3361             Exit Sub
        End If
    End If
3364     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Sub SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3370     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3371     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3373         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3375         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3377         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3378         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3379         If grew = 1 Then
3380             If i > 0 Then
3381                 RecordMitigation "start-point-select-type", True, True
3382                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3384             Exit Sub
        End If
    Next i
3387     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Sub

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3393     If candidate Is Nothing Then
3394         Set made = NewestFeature()
    Else
3396         Set made = candidate
    End If
3398     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3400     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3402     shown = made.Name
3403     For Each piece In Split(LCase$(wanted), "|")
3404         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3406     If shown = beforeName Or Not found Then
3407         stepLabel = currentIdentity & ": " & apiName
3408         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3410     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3415     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3417     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3421     If returned Then Exit Sub
3422     RecordMitigation "variable-helix-call-returned-false", False, True
3423     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3431     Set helixData = helix.GetDefinition()
3432     If helixData Is Nothing Then
3433         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3434         Exit Sub
    End If
3436     pitchCount = "n/a"
3437     If wantVariable Then
3438         pitchCount = "unreadable"
3439         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3441         pitchCount = CStr(helixData.PitchCount)
3442         If Err.Number <> 0 Then pitchCount = "unreadable"
3443         Err.Clear
3444         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3447     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3449     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3454     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3455     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3457         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3459     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3461         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3463     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3465         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3467     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3468     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3475     doc.ClearSelection2 True
3476     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3477     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3479     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3480     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3481     HelixReadBack made, expected, label, False
3482     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Defined by pitch and revolution; every later
    ' region's Height argument carries its cumulative revolutions.
    Dim beforeName As String, candidate As Object, made As Object, i As Long
    stepLabel = currentIdentity & ": ClearSelection2"
3490     doc.ClearSelection2 True
3491     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3492     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3494     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, swHelixDefinedBy_PitchAndRevolution, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3496     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3497     For i = 1 To (UBound(regions) + 1) \ 3 - 1
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3499         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(regions(3 * i), regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3502     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3503     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3504     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3505     Set BuildVariableHelix = made
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve (mark 0) and coincident with its start point (mark 1).
    Dim beforeName As String, made As Object, summary As String
    stepLabel = currentIdentity & ": ClearSelection2"
3512     doc.ClearSelection2 True
3513     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3514     SelectStartPoint x, y, z
3515     summary = SelectionSummary()
3516     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3518     Set made = doc.FeatureManager.InsertRefPlane(swRefPlaneReferenceConstraint_Perpendicular, 0#, swRefPlaneReferenceConstraint_Coincident, 0#, 0, 0#)
3519     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3520     Set PlaneNormalToCurve = made
End Function

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3526     doc.ClearSelection2 True
3527     sketchPlane = "on_plane"
3528     Require planeFeature, "Profile plane was not built"
3529     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3531     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3533     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3538     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3539     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3540     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3547     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3549     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3551     Set centrePoint = circleSegment.GetCenterPoint2()
3552     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3554     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3556     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3558     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3560     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3562     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3563     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3565     doc.SketchAddConstraints "sgATPIERCE"
3566     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3567     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3569     doc.ClearSelection2 True
3570     Exit Sub
Skipped:
3572     reason = Err.Description
3573     On Error Resume Next
3574     RecordMitigation "pierce-relation-skipped", True, True
3575     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3576     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3578     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3582     Select Case index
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
3694     Select Case index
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
3806     Select Case index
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
3818     Select Case index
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
3930     checkFailures = ""
3931     checkReport = ""
3932     Select Case index
        Case 0
3934             ExpectVolume 6000.0#
3935             ExpectBound 0, -1, -10.0#
3936             ExpectBound 1, -1, -15.0#
3937             ExpectBound 2, -1, 0.0#
3938             ExpectBound 0, 1, 10.0#
3939             ExpectBound 1, 1, 15.0#
3940             ExpectBound 2, 1, 10.0#
        Case 1
3942             ExpectVolume 7200.0#
3943             ExpectBound 0, -1, -10.0#
3944             ExpectBound 1, -1, -15.0#
3945             ExpectBound 2, -1, 0.0#
3946             ExpectBound 0, 1, 10.0#
3947             ExpectBound 1, 1, 15.0#
3948             ExpectBound 2, 1, 12.0#
        Case 2
3950             ExpectVolume 62831.85#
3951             ExpectBound 0, -1, -30.0#
3952             ExpectBound 1, -1, -30.0#
3953             ExpectBound 2, -1, 0.0#
3954             ExpectBound 0, 1, 30.0#
3955             ExpectBound 1, 1, 30.0#
3956             ExpectBound 2, 1, 40.0#
        Case 3
3958             ExpectVolume 47123.89#
3959             ExpectBound 2, -1, 0.0#
3960             ExpectBound 2, 1, 40.0#
        Case 4
3962             ExpectVolume 5803.65#
3963             ExpectBound 0, -1, -10.0#
3964             ExpectBound 1, -1, -15.0#
3965             ExpectBound 2, -1, 0.0#
3966             ExpectBound 0, 1, 10.0#
3967             ExpectBound 1, 1, 15.0#
3968             ExpectBound 2, 1, 10.0#
        Case 5
3970             ExpectVolume 5671.7#
3971             ExpectBound 0, -1, -10.0#
3972             ExpectBound 1, -1, -15.0#
3973             ExpectBound 2, -1, 0.0#
3974             ExpectBound 0, 1, 10.0#
3975             ExpectBound 1, 1, 15.0#
3976             ExpectBound 2, 1, 10.0#
        Case 6
3978             ExpectVolume 5991.42#
3979             ExpectBound 0, -1, -10.0#
3980             ExpectBound 1, -1, -15.0#
3981             ExpectBound 2, -1, 0.0#
3982             ExpectBound 0, 1, 10.0#
3983             ExpectBound 1, 1, 15.0#
3984             ExpectBound 2, 1, 10.0#
        Case 7
3986             ExpectVolume 5980.69#
3987             ExpectBound 0, -1, -10.0#
3988             ExpectBound 1, -1, -15.0#
3989             ExpectBound 2, -1, 0.0#
3990             ExpectBound 0, 1, 10.0#
3991             ExpectBound 1, 1, 15.0#
3992             ExpectBound 2, 1, 10.0#
        Case 8
3994             ExpectVolume 5982.83#
3995             ExpectBound 0, -1, -10.0#
3996             ExpectBound 1, -1, -15.0#
3997             ExpectBound 2, -1, 0.0#
3998             ExpectBound 0, 1, 10.0#
3999             ExpectBound 1, 1, 15.0#
4000             ExpectBound 2, 1, 10.0#
        Case 9
4002             ExpectBound 0, -1, -10.0#
4003             ExpectBound 1, -1, -15.0#
4004             ExpectBound 2, -1, 0.0#
4005             ExpectBound 0, 1, 10.0#
4006             ExpectBound 1, 1, 15.0#
4007             ExpectBound 2, 1, 10.0#
        Case 10
4009             ExpectBound 0, -1, -10.0#
4010             ExpectBound 1, -1, -15.0#
4011             ExpectBound 2, -1, 0.0#
4012             ExpectBound 0, 1, 10.0#
4013             ExpectBound 1, 1, 15.0#
4014             ExpectBound 2, 1, 10.0#
        Case 11
4016             ExpectVolume 5990.0#
4017             ExpectBound 0, -1, -10.0#
4018             ExpectBound 1, -1, -15.0#
4019             ExpectBound 2, -1, 0.0#
4020             ExpectBound 0, 1, 10.0#
4021             ExpectBound 1, 1, 15.0#
4022             ExpectBound 2, 1, 10.0#
        Case 12
4024             ExpectVolume 5977.5#
4025             ExpectBound 0, -1, -10.0#
4026             ExpectBound 1, -1, -15.0#
4027             ExpectBound 2, -1, 0.0#
4028             ExpectBound 0, 1, 10.0#
4029             ExpectBound 1, 1, 15.0#
4030             ExpectBound 2, 1, 10.0#
        Case 13
4032             ExpectVolume 5980.0#
4033             ExpectBound 0, -1, -10.0#
4034             ExpectBound 1, -1, -15.0#
4035             ExpectBound 2, -1, 0.0#
4036             ExpectBound 0, 1, 10.0#
4037             ExpectBound 1, 1, 15.0#
4038             ExpectBound 2, 1, 10.0#
        Case 14
4040             ExpectVolume 5980.0#
4041             ExpectBound 0, -1, -10.0#
4042             ExpectBound 1, -1, -15.0#
4043             ExpectBound 2, -1, 0.0#
4044             ExpectBound 0, 1, 10.0#
4045             ExpectBound 1, 1, 15.0#
4046             ExpectBound 2, 1, 10.0#
        Case 15
4048             ExpectVolume 5976.91#
4049             ExpectBound 0, -1, -10.0#
4050             ExpectBound 1, -1, -15.0#
4051             ExpectBound 2, -1, 0.0#
4052             ExpectBound 0, 1, 10.0#
4053             ExpectBound 1, 1, 15.0#
4054             ExpectBound 2, 1, 10.0#
        Case 16
4056             ExpectVolume 5976.91#
4057             ExpectBound 0, -1, -10.0#
4058             ExpectBound 1, -1, -15.0#
4059             ExpectBound 2, -1, 0.0#
4060             ExpectBound 0, 1, 10.0#
4061             ExpectBound 1, 1, 15.0#
4062             ExpectBound 2, 1, 10.0#
        Case 17
4064             ExpectVolume 2098.5#
4065             ExpectBound 0, -1, -10.0#
4066             ExpectBound 1, -1, -15.0#
4067             ExpectBound 2, -1, 0.0#
4068             ExpectBound 0, 1, 10.0#
4069             ExpectBound 1, 1, 15.0#
4070             ExpectBound 2, 1, 10.0#
        Case 18
4072             ExpectVolume 2672.0#
4073             ExpectBound 0, -1, -10.0#
4074             ExpectBound 1, -1, -15.0#
4075             ExpectBound 2, -1, 0.0#
4076             ExpectBound 0, 1, 10.0#
4077             ExpectBound 1, 1, 15.0#
4078             ExpectBound 2, 1, 10.0#
        Case 19
4080             ExpectVolume 11623.01#
4081             ExpectBound 0, -1, 0.0#
4082             ExpectBound 1, -1, 0.0#
4083             ExpectBound 2, -1, 0.0#
4084             ExpectBound 0, 1, 60.0#
4085             ExpectBound 1, 1, 40.0#
4086             ExpectBound 2, 1, 5.0#
        Case 20
4088             ExpectVolume 11497.35#
4089             ExpectBound 0, -1, 0.0#
4090             ExpectBound 1, -1, 0.0#
4091             ExpectBound 2, -1, 0.0#
4092             ExpectBound 0, 1, 60.0#
4093             ExpectBound 1, 1, 40.0#
4094             ExpectBound 2, 1, 5.0#
        Case 21
4096             ExpectVolume 13288.94#
4097             ExpectBound 0, -1, -30.0#
4098             ExpectBound 1, -1, -30.0#
4099             ExpectBound 2, -1, 0.0#
4100             ExpectBound 0, 1, 30.0#
4101             ExpectBound 1, 1, 30.0#
4102             ExpectBound 2, 1, 5.0#
        Case 22
4104             ExpectVolume 13006.19#
4105             ExpectBound 0, -1, -30.0#
4106             ExpectBound 1, -1, -30.0#
4107             ExpectBound 2, -1, 0.0#
4108             ExpectBound 0, 1, 30.0#
4109             ExpectBound 1, 1, 30.0#
4110             ExpectBound 2, 1, 5.0#
        Case 23
4112             ExpectVolume 6250.0#
4113             ExpectBound 0, -1, -10.0#
4114             ExpectBound 1, -1, -20.0#
4115             ExpectBound 2, -1, 0.0#
4116             ExpectBound 0, 1, 10.0#
4117             ExpectBound 1, 1, 20.0#
4118             ExpectBound 2, 1, 10.0#
        Case 24
4120             ExpectVolume 6300.0#
4121             ExpectBound 0, -1, -10.0#
4122             ExpectBound 1, -1, -20.0#
4123             ExpectBound 2, -1, 0.0#
4124             ExpectBound 0, 1, 10.0#
4125             ExpectBound 1, 1, 20.0#
4126             ExpectBound 2, 1, 10.0#
        Case 25
4128             ExpectVolume 825.71#
        Case 26
4130             ExpectVolume 1290.17#
        Case 27
4132             ExpectBound 0, -1, -10.0#
4133             ExpectBound 1, -1, -10.0#
4134             ExpectBound 2, -1, 0.0#
4135             ExpectBound 0, 1, 10.0#
4136             ExpectBound 1, 1, 10.0#
4137             ExpectBound 2, 1, 30.0#
        Case 28
4139             ExpectBound 0, -1, -10.0#
4140             ExpectBound 1, -1, -10.0#
4141             ExpectBound 2, -1, 0.0#
4142             ExpectBound 0, 1, 10.0#
4143             ExpectBound 1, 1, 10.0#
4144             ExpectBound 2, 1, 40.0#
        Case 29
4146             ExpectVolume 6000.0#
4147             ExpectSize 0, 20.0#
4148             ExpectSize 1, 30.0#
4149             ExpectSize 2, 10.0#
        Case 30
4151             ExpectVolume 9375.0#
4152             ExpectSize 0, 25.0#
4153             ExpectSize 1, 30.0#
4154             ExpectSize 2, 12.5#
        Case 31
4156             ExpectVolume 392.7#
4157             ExpectBound 0, -1, -5.0#
4158             ExpectBound 1, -1, -5.0#
4159             ExpectBound 2, -1, 15.0#
4160             ExpectBound 0, 1, 5.0#
4161             ExpectBound 1, 1, 5.0#
4162             ExpectBound 2, 1, 20.0#
        Case 32
4164             ExpectVolume 392.7#
4165             ExpectBound 0, -1, -5.0#
4166             ExpectBound 1, -1, -5.0#
4167             ExpectBound 2, -1, 20.0#
4168             ExpectBound 0, 1, 5.0#
4169             ExpectBound 1, 1, 5.0#
4170             ExpectBound 2, 1, 25.0#
        Case 33
4172             ExpectVolume 299.43#
        Case 34
4174             ExpectVolume 318.09#
        Case 35
4176             ExpectVolume 6000.0#
4177             ExpectBound 0, -1, -10.0#
4178             ExpectBound 1, -1, -15.0#
4179             ExpectBound 2, -1, 0.0#
4180             ExpectBound 0, 1, 10.0#
4181             ExpectBound 1, 1, 15.0#
4182             ExpectBound 2, 1, 10.0#
        Case 36
4184             ExpectVolume 6000.0#
4185             ExpectBound 0, -1, -10.0#
4186             ExpectBound 1, -1, -15.0#
4187             ExpectBound 2, -1, 0.0#
4188             ExpectBound 0, 1, 10.0#
4189             ExpectBound 1, 1, 15.0#
4190             ExpectBound 2, 1, 10.0#
        Case 37
4192             ExpectVolume 392.7#
4193             ExpectSize 0, 5.0#
4194             ExpectSize 1, 5.0#
4195             ExpectSize 2, 20.0#
        Case 38
4197             ExpectVolume 12000.0#
4198             ExpectBound 0, -1, 0.0#
4199             ExpectBound 1, -1, 0.0#
4200             ExpectBound 2, -1, 0.0#
4201             ExpectBound 0, 1, 100.0#
4202             ExpectBound 1, 1, 60.0#
4203             ExpectBound 2, 1, 2.0#
4204             ExpectSheet "bend_radius", 1.0#
4205             ExpectSheet "k_factor", 0.44#
4206             ExpectSheet "thickness", 2.0#
        Case 39
4208             ExpectVolume 15000.0#
4209             ExpectBound 0, -1, 0.0#
4210             ExpectBound 1, -1, 0.0#
4211             ExpectBound 2, -1, 0.0#
4212             ExpectBound 0, 1, 100.0#
4213             ExpectBound 1, 1, 60.0#
4214             ExpectBound 2, 1, 2.5#
4215             ExpectSheet "bend_radius", 1.0#
4216             ExpectSheet "k_factor", 0.44#
4217             ExpectSheet "thickness", 2.5#
        Case 40
4219             ExpectVolume 15428.32#
4220             ExpectBound 0, -1, 0.0#
4221             ExpectBound 1, -1, 0.0#
4222             ExpectBound 2, -1, 0.0#
4223             ExpectBound 0, 1, 100.0#
4224             ExpectBound 2, 1, 20.0#
4225             ExpectSheet "bend_radius", 1.0#
4226             ExpectSheet "k_factor", 0.44#
4227             ExpectSheet "thickness", 2.0#
        Case 41
4229             ExpectVolume 16428.32#
4230             ExpectBound 0, -1, 0.0#
4231             ExpectBound 1, -1, 0.0#
4232             ExpectBound 2, -1, 0.0#
4233             ExpectBound 0, 1, 100.0#
4234             ExpectBound 2, 1, 25.0#
4235             ExpectSheet "bend_radius", 1.0#
4236             ExpectSheet "k_factor", 0.44#
4237             ExpectSheet "thickness", 2.0#
        Case 42
4239             ExpectSheet "bend_radius", 1.0#
4240             ExpectSheet "k_factor", 0.44#
4241             ExpectSheet "thickness", 2.0#
        Case 43
4243             ExpectSheet "bend_radius", 1.0#
4244             ExpectSheet "k_factor", 0.44#
4245             ExpectSheet "thickness", 2.0#
        Case 44
4247             ExpectSheet "bend_radius", 1.0#
4248             ExpectSheet "k_factor", 0.44#
4249             ExpectSheet "thickness", 2.0#
        Case 45
4251             ExpectBound 0, -1, 0.0#
4252             ExpectBound 1, -1, 0.0#
4253             ExpectBound 2, -1, 0.0#
4254             ExpectBound 0, 1, 100.0#
4255             ExpectBound 2, 1, 20.0#
4256             ExpectSheet "bend_radius", 1.0#
4257             ExpectSheet "k_factor", 0.44#
4258             ExpectSheet "thickness", 2.0#
        Case 46
4260             ExpectBound 0, -1, 0.0#
4261             ExpectBound 1, -1, 0.0#
4262             ExpectBound 2, -1, 0.0#
4263             ExpectBound 0, 1, 100.0#
4264             ExpectBound 2, 1, 20.0#
4265             ExpectSheet "bend_radius", 1.0#
4266             ExpectSheet "k_factor", 0.44#
4267             ExpectSheet "thickness", 2.0#
        Case 47
4269             ExpectVolume 15428.32#
4270             ExpectBound 0, -1, 0.0#
4271             ExpectBound 1, -1, 0.0#
4272             ExpectBound 2, -1, 0.0#
4273             ExpectBound 0, 1, 100.0#
4274             ExpectBound 2, 1, 20.0#
4275             ExpectSheet "bend_radius", 1.0#
4276             ExpectSheet "k_factor", 0.44#
4277             ExpectSheet "thickness", 2.0#
        Case 49
4279             ExpectBound 0, -1, 0.0#
4280             ExpectBound 1, -1, 0.0#
4281             ExpectBound 2, -1, 0.0#
4282             ExpectBound 2, 1, 20.0#
4283             ExpectSheet "bend_radius", 1.0#
4284             ExpectSheet "k_factor", 0.44#
4285             ExpectSheet "thickness", 2.0#
        Case 50
4287             ExpectBound 0, -1, 0.0#
4288             ExpectBound 1, -1, 0.0#
4289             ExpectBound 2, -1, 0.0#
4290             ExpectBound 2, 1, 20.0#
4291             ExpectSheet "bend_radius", 1.0#
4292             ExpectSheet "k_factor", 0.44#
4293             ExpectSheet "thickness", 2.0#
        Case 51
4295             ExpectBound 0, -1, 0.0#
4296             ExpectBound 1, -1, 0.0#
4297             ExpectBound 2, -1, 0.0#
4298             ExpectBound 2, 1, 20.0#
4299             ExpectSheet "bend_radius", 1.0#
4300             ExpectSheet "k_factor", 0.44#
4301             ExpectSheet "thickness", 2.0#
        Case 52
4303             ExpectBound 0, -1, 0.0#
4304             ExpectBound 1, -1, 0.0#
4305             ExpectBound 2, -1, 0.0#
4306             ExpectBound 2, 1, 20.0#
4307             ExpectSheet "bend_radius", 1.0#
4308             ExpectSheet "k_factor", 0.44#
4309             ExpectSheet "thickness", 2.0#
        Case 53
4311             ExpectBound 0, -1, 0.0#
4312             ExpectBound 1, -1, 0.0#
4313             ExpectBound 2, -1, 0.0#
4314             ExpectBound 2, 1, 20.0#
4315             ExpectSheet "bend_radius", 1.0#
4316             ExpectSheet "k_factor", 0.44#
4317             ExpectSheet "thickness", 2.0#
        Case 54
4319             ExpectBound 0, -1, 0.0#
4320             ExpectBound 1, -1, 0.0#
4321             ExpectBound 2, -1, 0.0#
4322             ExpectBound 2, 1, 20.0#
4323             ExpectSheet "bend_radius", 1.0#
4324             ExpectSheet "k_factor", 0.44#
4325             ExpectSheet "thickness", 2.0#
        Case 55
4327             ExpectVolume 16970.8#
4328             ExpectSheet "bend_radius", 1.0#
4329             ExpectSheet "k_factor", 0.44#
4330             ExpectSheet "thickness", 2.0#
        Case 56
4332             ExpectVolume 17027.88#
4333             ExpectSheet "bend_radius", 1.0#
4334             ExpectSheet "k_factor", 0.44#
4335             ExpectSheet "thickness", 2.0#
        Case 60
4337             ExpectVolume 16970.8#
4338             ExpectSheet "bend_radius", 1.0#
4339             ExpectSheet "k_factor", 0.44#
4340             ExpectSheet "thickness", 2.0#
        Case 61
4342             ExpectSheet "bend_radius", 1.0#
4343             ExpectSheet "k_factor", 0.44#
4344             ExpectSheet "thickness", 2.0#
        Case 62
4346             ExpectBound 0, -1, 0.0#
4347             ExpectBound 1, -1, 0.0#
4348             ExpectBound 2, -1, 0.0#
4349             ExpectBound 2, 1, 20.0#
4350             ExpectSheet "bend_radius", 1.0#
4351             ExpectSheet "k_factor", 0.44#
4352             ExpectSheet "thickness", 2.0#
        Case 63
4354             ExpectVolume 15428.32#
4355             ExpectSheet "bend_radius", 1.0#
4356             ExpectSheet "k_factor", 0.44#
4357             ExpectSheet "thickness", 2.0#
        Case 64
4359             ExpectVolume 15428.32#
4360             ExpectSheet "bend_radius", 1.0#
4361             ExpectSheet "k_factor", 0.44#
4362             ExpectSheet "thickness", 2.0#
        Case 65
4364             ExpectVolume 15428.32#
4365             ExpectSheet "bend_radius", 1.0#
4366             ExpectSheet "k_factor", 0.44#
4367             ExpectSheet "thickness", 2.0#
        Case 66
4369             ExpectVolume 15428.32#
4370             ExpectSheet "bend_radius", 1.0#
4371             ExpectSheet "k_factor", 0.44#
4372             ExpectSheet "thickness", 2.0#
        Case 67
4374             ExpectVolume 11996.14#
4375             ExpectBound 0, -1, 0.0#
4376             ExpectBound 1, -1, 0.0#
4377             ExpectBound 2, -1, 0.0#
4378             ExpectBound 0, 1, 100.0#
4379             ExpectBound 1, 1, 60.0#
4380             ExpectBound 2, 1, 2.0#
4381             ExpectSheet "bend_radius", 1.0#
4382             ExpectSheet "k_factor", 0.44#
4383             ExpectSheet "thickness", 2.0#
        Case 68
4385             ExpectVolume 11989.27#
4386             ExpectBound 0, -1, 0.0#
4387             ExpectBound 1, -1, 0.0#
4388             ExpectBound 2, -1, 0.0#
4389             ExpectBound 0, 1, 100.0#
4390             ExpectBound 1, 1, 60.0#
4391             ExpectBound 2, 1, 2.0#
4392             ExpectSheet "bend_radius", 1.0#
4393             ExpectSheet "k_factor", 0.44#
4394             ExpectSheet "thickness", 2.0#
        Case 69
4396             ExpectVolume 11984.55#
4397             ExpectBound 0, -1, 0.0#
4398             ExpectBound 1, -1, 0.0#
4399             ExpectBound 2, -1, 0.0#
4400             ExpectBound 0, 1, 100.0#
4401             ExpectBound 1, 1, 60.0#
4402             ExpectBound 2, 1, 2.0#
4403             ExpectSheet "bend_radius", 1.0#
4404             ExpectSheet "k_factor", 0.44#
4405             ExpectSheet "thickness", 2.0#
        Case 70
4407             ExpectVolume 11943.45#
4408             ExpectBound 0, -1, 0.0#
4409             ExpectBound 1, -1, 0.0#
4410             ExpectBound 2, -1, 0.0#
4411             ExpectBound 0, 1, 100.0#
4412             ExpectBound 1, 1, 60.0#
4413             ExpectBound 2, 1, 2.0#
4414             ExpectSheet "bend_radius", 1.0#
4415             ExpectSheet "k_factor", 0.44#
4416             ExpectSheet "thickness", 2.0#
        Case 71
4418             ExpectVolume 11830.35#
4419             ExpectBound 0, -1, 0.0#
4420             ExpectBound 1, -1, 0.0#
4421             ExpectBound 2, -1, 0.0#
4422             ExpectBound 0, 1, 100.0#
4423             ExpectBound 1, 1, 60.0#
4424             ExpectBound 2, 1, 2.0#
4425             ExpectSheet "bend_radius", 1.0#
4426             ExpectSheet "k_factor", 0.44#
4427             ExpectSheet "thickness", 2.0#
        Case 72
4429             ExpectVolume 11660.71#
4430             ExpectBound 0, -1, 0.0#
4431             ExpectBound 1, -1, 0.0#
4432             ExpectBound 2, -1, 0.0#
4433             ExpectBound 0, 1, 100.0#
4434             ExpectBound 1, 1, 60.0#
4435             ExpectBound 2, 1, 2.0#
4436             ExpectSheet "bend_radius", 1.0#
4437             ExpectSheet "k_factor", 0.44#
4438             ExpectSheet "thickness", 2.0#
        Case 73
4440             ExpectVolume 11660.71#
4441             ExpectBound 0, -1, 0.0#
4442             ExpectBound 1, -1, 0.0#
4443             ExpectBound 2, -1, 0.0#
4444             ExpectBound 0, 1, 100.0#
4445             ExpectBound 1, 1, 60.0#
4446             ExpectBound 2, 1, 2.0#
4447             ExpectSheet "bend_radius", 1.0#
4448             ExpectSheet "k_factor", 0.44#
4449             ExpectSheet "thickness", 2.0#
        Case 97
4451             ExpectVolume 792.06#
4452             ExpectBound 0, -1, -11.0#
4453             ExpectBound 1, -1, -0.997#
4454             ExpectBound 2, -1, -11.0#
4455             ExpectBound 0, 1, 11.0#
4456             ExpectBound 1, 1, 20.997#
4457             ExpectBound 2, 1, 11.0#
        Case 98
4459             ExpectVolume 792.06#
4460             ExpectBound 0, -1, -11.0#
4461             ExpectBound 1, -1, -20.997#
4462             ExpectBound 2, -1, -11.0#
4463             ExpectBound 0, 1, 11.0#
4464             ExpectBound 1, 1, 0.997#
4465             ExpectBound 2, 1, 11.0#
        Case 99
4467             ExpectVolume 792.06#
4468             ExpectBound 0, -1, -11.0#
4469             ExpectBound 1, -1, -0.997#
4470             ExpectBound 2, -1, -11.0#
4471             ExpectBound 0, 1, 11.0#
4472             ExpectBound 1, 1, 20.997#
4473             ExpectBound 2, 1, 11.0#
        Case 100
4475             ExpectVolume 792.06#
4476             ExpectBound 0, -1, -11.0#
4477             ExpectBound 1, -1, -0.997#
4478             ExpectBound 2, -1, -11.0#
4479             ExpectBound 0, 1, 11.0#
4480             ExpectBound 1, 1, 20.997#
4481             ExpectBound 2, 1, 11.0#
        Case 101
4483             ExpectVolume 792.06#
4484             ExpectBound 0, -1, -11.0#
4485             ExpectBound 1, -1, -0.997#
4486             ExpectBound 2, -1, -11.0#
4487             ExpectBound 0, 1, 11.0#
4488             ExpectBound 1, 1, 20.997#
4489             ExpectBound 2, 1, 11.0#
        Case 102
4491             ExpectVolume 1580.51#
4492             ExpectBound 1, -1, -1.0#
4493             ExpectBound 1, 1, 1.0#
4494             ExpectSize 0, 59.512#
4495             ExpectSize 1, 2.0#
4496             ExpectSize 2, 57.023#
        Case 103
4498             ExpectBound 1, -1, -0.997#
4499             ExpectBound 1, 1, 20.998#
4500             ExpectSize 0, 28.612#
4501             ExpectSize 1, 21.995#
4502             ExpectSize 2, 28.173#
        Case 104
4504             ExpectBound 0, -1, -11.0#
4505             ExpectBound 1, -1, -0.997#
4506             ExpectBound 2, -1, -11.0#
4507             ExpectBound 0, 1, 11.0#
4508             ExpectBound 2, 1, 11.0#
        Case 105
4510             ExpectVolume 9608.63#
4511             ExpectBound 0, -1, 0.0#
4512             ExpectBound 1, -1, 0.0#
4513             ExpectBound 2, -1, 0.0#
4514             ExpectBound 0, 1, 40.0#
4515             ExpectBound 1, 1, 30.0#
4516             ExpectBound 2, 1, 30.0#
    End Select
4518     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
4522     Select Case index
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
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
4539     Select Case index
        Case 49
4541             If number = 1 Then CandidateName = "length-less-thickness"
4542             If number = 2 Then CandidateName = "profile-less-thickness"
4543             If number = 3 Then CandidateName = "offset-less-thickness"
4544             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
4546             If number = 1 Then CandidateName = "length-less-thickness"
4547             If number = 2 Then CandidateName = "profile-less-thickness"
4548             If number = 3 Then CandidateName = "offset-less-thickness"
4549             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
4551             If number = 1 Then CandidateName = "length-less-thickness"
4552             If number = 2 Then CandidateName = "profile-less-thickness"
4553             If number = 3 Then CandidateName = "offset-less-thickness"
4554             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
4556             If number = 1 Then CandidateName = "length-less-thickness"
4557             If number = 2 Then CandidateName = "profile-less-thickness"
4558             If number = 3 Then CandidateName = "offset-less-thickness"
4559             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
4561             If number = 1 Then CandidateName = "length-less-thickness"
4562             If number = 2 Then CandidateName = "profile-less-thickness"
4563             If number = 3 Then CandidateName = "offset-less-thickness"
4564             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
4566             If number = 1 Then CandidateName = "length-less-thickness"
4567             If number = 2 Then CandidateName = "profile-less-thickness"
4568             If number = 3 Then CandidateName = "offset-less-thickness"
4569             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
4571             If number = 1 Then CandidateName = "reverse-false"
4572             If number = 2 Then CandidateName = "reverse-true"
4573             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4574             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
4576             If number = 1 Then CandidateName = "reverse-false"
4577             If number = 2 Then CandidateName = "reverse-true"
4578             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4579             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
4581             If number = 1 Then CandidateName = "reverse-false"
4582             If number = 2 Then CandidateName = "reverse-true"
4583             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4584             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
4586             If number = 1 Then CandidateName = "reverse-false"
4587             If number = 2 Then CandidateName = "reverse-true"
4588             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4589             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
4591             If number = 1 Then CandidateName = "length-less-thickness"
4592             If number = 2 Then CandidateName = "profile-less-thickness"
4593             If number = 3 Then CandidateName = "offset-less-thickness"
4594             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
4596             If number = 1 Then CandidateName = "edge-distance-align1"
4597             If number = 2 Then CandidateName = "edge-distance-align2"
4598             If number = 3 Then CandidateName = "face-distance-align1"
4599             If number = 4 Then CandidateName = "face-distance-align2"
4600             If number = 5 Then CandidateName = "face-distance-flip"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
4605     Select Case index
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
4717     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4721     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4727     Select Case index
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
4803             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4804             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
4806             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4807             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
4809             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4810             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
4812             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4813             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
4815             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4816             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
4818             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4819             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
4821             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4822             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
4824             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4825             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
4827             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4828             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
4830             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4831             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
4833             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4834             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
4836             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4837             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
4839             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4840             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
4842             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4843             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
4845             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4846             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
4848             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4849             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
4851             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4852             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
4854             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4855             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
4857             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4858             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
4860             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4861             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
4863             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4864             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
4866             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4867             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
4869             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4870             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
4881             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
4886     Select Case index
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
4919     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4922     doc.ClearSelection2 True
4923     StartSketch "XY", Nothing, 0.0#
4924     p = LocalPoint(0.0#, 0.0#, 0.0#)
4925     q = p
4926     p(0) = p(0) - 0.01#
4927     p(1) = p(1) - 0.015#
4928     q(0) = q(0) + 0.01#
4929     q(1) = q(1) + 0.015#
4930     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4931     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4933     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4934     EndEntity
4935     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4936     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4937     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4939     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4941     doc.SketchManager.InsertSketch True
4942     Set feature = NewestFeature()
4943     Remember "0", feature
4944     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4947     doc.ClearSelection2 True
4948     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4950     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4952     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4953     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4961     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4964     doc.ClearSelection2 True
4965     StartSketch "XY", Nothing, 0.0#
4966     p = LocalPoint(0.0#, 0.0#, 0.0#)
4967     q = p
4968     p(0) = p(0) - 0.01#
4969     p(1) = p(1) - 0.015#
4970     q(0) = q(0) + 0.01#
4971     q(1) = q(1) + 0.015#
4972     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4973     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4975     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4976     EndEntity
4977     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4978     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4979     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4981     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4983     doc.SketchManager.InsertSketch True
4984     Set feature = NewestFeature()
4985     Remember "0", feature
4986     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4989     doc.ClearSelection2 True
4990     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4992     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4994     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4995     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5004     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5005     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5007     doc.ClearSelection2 True
5008     StartSketch "XZ", Nothing, 0.0#
5009     p = LocalPoint(0.02#, 0.0#, 0.0#)
5010     q = LocalPoint(0.03#, 0.0#, 0.04#)
5011     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5012     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5014     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5015     EndEntity
5016     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5017     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5018     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5020     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5022     doc.SketchManager.InsertSketch True
5023     Set feature = NewestFeature()
5024     Remember "0", feature
5025     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5028     doc.ClearSelection2 True
5029     Set feature = Ref("last")
5030     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5032     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5034     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5036     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5038     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5039     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5048     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5049     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5051     doc.ClearSelection2 True
5052     StartSketch "XZ", Nothing, 0.0#
5053     p = LocalPoint(0.02#, 0.0#, 0.0#)
5054     q = LocalPoint(0.03#, 0.0#, 0.04#)
5055     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5056     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5058     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5059     EndEntity
5060     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5061     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5062     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5064     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5066     doc.SketchManager.InsertSketch True
5067     Set feature = NewestFeature()
5068     Remember "0", feature
5069     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5072     doc.ClearSelection2 True
5073     Set feature = Ref("last")
5074     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5076     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5078     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5080     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5082     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5083     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5092     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5095     doc.ClearSelection2 True
5096     StartSketch "XY", Nothing, 0.0#
5097     p = LocalPoint(0.0#, 0.0#, 0.0#)
5098     q = p
5099     p(0) = p(0) - 0.01#
5100     p(1) = p(1) - 0.015#
5101     q(0) = q(0) + 0.01#
5102     q(1) = q(1) + 0.015#
5103     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5104     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5106     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5107     EndEntity
5108     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5109     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5110     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5112     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5114     doc.SketchManager.InsertSketch True
5115     Set feature = NewestFeature()
5116     Remember "0", feature
5117     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5120     doc.ClearSelection2 True
5121     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5123     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5125     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5126     Remember "1", feature
5127     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5130     doc.ClearSelection2 True
5131     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5132     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5134     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5135     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5144     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5147     doc.ClearSelection2 True
5148     StartSketch "XY", Nothing, 0.0#
5149     p = LocalPoint(0.0#, 0.0#, 0.0#)
5150     q = p
5151     p(0) = p(0) - 0.01#
5152     p(1) = p(1) - 0.015#
5153     q(0) = q(0) + 0.01#
5154     q(1) = q(1) + 0.015#
5155     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5156     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5158     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5159     EndEntity
5160     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5161     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5162     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5164     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5166     doc.SketchManager.InsertSketch True
5167     Set feature = NewestFeature()
5168     Remember "0", feature
5169     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5172     doc.ClearSelection2 True
5173     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5175     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5177     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5178     Remember "1", feature
5179     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5182     doc.ClearSelection2 True
5183     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5184     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5186     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5187     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5195     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5198     doc.ClearSelection2 True
5199     StartSketch "XY", Nothing, 0.0#
5200     p = LocalPoint(0.0#, 0.0#, 0.0#)
5201     q = p
5202     p(0) = p(0) - 0.01#
5203     p(1) = p(1) - 0.015#
5204     q(0) = q(0) + 0.01#
5205     q(1) = q(1) + 0.015#
5206     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5207     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5209     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5210     EndEntity
5211     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5212     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5213     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5215     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5217     doc.SketchManager.InsertSketch True
5218     Set feature = NewestFeature()
5219     Remember "0", feature
5220     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5223     doc.ClearSelection2 True
5224     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5226     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5228     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5229     Remember "1", feature
5230     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5233     doc.ClearSelection2 True
5234     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5236     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5237     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5238     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5246     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5249     doc.ClearSelection2 True
5250     StartSketch "XY", Nothing, 0.0#
5251     p = LocalPoint(0.0#, 0.0#, 0.0#)
5252     q = p
5253     p(0) = p(0) - 0.01#
5254     p(1) = p(1) - 0.015#
5255     q(0) = q(0) + 0.01#
5256     q(1) = q(1) + 0.015#
5257     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5258     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5260     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5261     EndEntity
5262     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5263     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5264     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5266     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5268     doc.SketchManager.InsertSketch True
5269     Set feature = NewestFeature()
5270     Remember "0", feature
5271     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5274     doc.ClearSelection2 True
5275     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5277     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5279     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5280     Remember "1", feature
5281     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5284     doc.ClearSelection2 True
5285     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5287     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5288     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5289     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5297     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5300     doc.ClearSelection2 True
5301     StartSketch "XY", Nothing, 0.0#
5302     p = LocalPoint(0.0#, 0.0#, 0.0#)
5303     q = p
5304     p(0) = p(0) - 0.01#
5305     p(1) = p(1) - 0.015#
5306     q(0) = q(0) + 0.01#
5307     q(1) = q(1) + 0.015#
5308     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5309     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5311     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5312     EndEntity
5313     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5314     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5315     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5317     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5319     doc.SketchManager.InsertSketch True
5320     Set feature = NewestFeature()
5321     Remember "0", feature
5322     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5325     doc.ClearSelection2 True
5326     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5328     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5330     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5331     Remember "1", feature
5332     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5335     doc.ClearSelection2 True
5336     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5337     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5339     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5340     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5341     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5351     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5354     doc.ClearSelection2 True
5355     StartSketch "XY", Nothing, 0.0#
5356     p = LocalPoint(0.0#, 0.0#, 0.0#)
5357     q = p
5358     p(0) = p(0) - 0.01#
5359     p(1) = p(1) - 0.015#
5360     q(0) = q(0) + 0.01#
5361     q(1) = q(1) + 0.015#
5362     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5363     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5365     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5366     EndEntity
5367     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5368     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5369     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5371     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5373     doc.SketchManager.InsertSketch True
5374     Set feature = NewestFeature()
5375     Remember "0", feature
5376     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5379     doc.ClearSelection2 True
5380     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5382     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5384     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5385     Remember "1", feature
5386     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5389     doc.ClearSelection2 True
5390     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5391     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5392     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5393     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5395     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5396     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5397     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5398     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5399     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5409     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5412     doc.ClearSelection2 True
5413     StartSketch "XY", Nothing, 0.0#
5414     p = LocalPoint(0.0#, 0.0#, 0.0#)
5415     q = p
5416     p(0) = p(0) - 0.01#
5417     p(1) = p(1) - 0.015#
5418     q(0) = q(0) + 0.01#
5419     q(1) = q(1) + 0.015#
5420     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5421     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5423     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5424     EndEntity
5425     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5426     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5427     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5429     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5431     doc.SketchManager.InsertSketch True
5432     Set feature = NewestFeature()
5433     Remember "0", feature
5434     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5437     doc.ClearSelection2 True
5438     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5440     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5442     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5443     Remember "1", feature
5444     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5447     doc.ClearSelection2 True
5448     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5449     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5450     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5451     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5453     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5454     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5455     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5456     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5457     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5465     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5466     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5468     doc.ClearSelection2 True
5469     StartSketch "XY", Nothing, 0.0#
5470     p = LocalPoint(0.0#, 0.0#, 0.0#)
5471     q = p
5472     p(0) = p(0) - 0.01#
5473     p(1) = p(1) - 0.015#
5474     q(0) = q(0) + 0.01#
5475     q(1) = q(1) + 0.015#
5476     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5477     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5479     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5480     EndEntity
5481     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5482     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5483     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5485     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5487     doc.SketchManager.InsertSketch True
5488     Set feature = NewestFeature()
5489     Remember "0", feature
5490     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5491     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5493     doc.ClearSelection2 True
5494     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5496     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5498     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5499     Remember "1", feature
5500     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5503     doc.ClearSelection2 True
5504     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5506     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5507     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5508     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5516     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5519     doc.ClearSelection2 True
5520     StartSketch "XY", Nothing, 0.0#
5521     p = LocalPoint(0.0#, 0.0#, 0.0#)
5522     q = p
5523     p(0) = p(0) - 0.01#
5524     p(1) = p(1) - 0.015#
5525     q(0) = q(0) + 0.01#
5526     q(1) = q(1) + 0.015#
5527     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5528     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5530     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5531     EndEntity
5532     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5533     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5534     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5536     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5538     doc.SketchManager.InsertSketch True
5539     Set feature = NewestFeature()
5540     Remember "0", feature
5541     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5542     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5544     doc.ClearSelection2 True
5545     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5547     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5549     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5550     Remember "1", feature
5551     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5554     doc.ClearSelection2 True
5555     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5557     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5558     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5559     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5567     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5570     doc.ClearSelection2 True
5571     StartSketch "XY", Nothing, 0.0#
5572     p = LocalPoint(0.0#, 0.0#, 0.0#)
5573     q = p
5574     p(0) = p(0) - 0.01#
5575     p(1) = p(1) - 0.015#
5576     q(0) = q(0) + 0.01#
5577     q(1) = q(1) + 0.015#
5578     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5579     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5581     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5582     EndEntity
5583     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5584     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5585     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5587     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5589     doc.SketchManager.InsertSketch True
5590     Set feature = NewestFeature()
5591     Remember "0", feature
5592     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5595     doc.ClearSelection2 True
5596     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5598     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5600     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5601     Remember "1", feature
5602     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5605     doc.ClearSelection2 True
5606     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5607     If swMajor >= 34 Then
5608         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5610         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5613         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5615     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5616     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5624     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5627     doc.ClearSelection2 True
5628     StartSketch "XY", Nothing, 0.0#
5629     p = LocalPoint(0.0#, 0.0#, 0.0#)
5630     q = p
5631     p(0) = p(0) - 0.01#
5632     p(1) = p(1) - 0.015#
5633     q(0) = q(0) + 0.01#
5634     q(1) = q(1) + 0.015#
5635     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5636     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5638     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5639     EndEntity
5640     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5641     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5642     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5644     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5646     doc.SketchManager.InsertSketch True
5647     Set feature = NewestFeature()
5648     Remember "0", feature
5649     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5650     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5652     doc.ClearSelection2 True
5653     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5655     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5657     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5658     Remember "1", feature
5659     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5662     doc.ClearSelection2 True
5663     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5664     If swMajor >= 34 Then
5665         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5667         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5670         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5672     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5673     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5681     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5684     doc.ClearSelection2 True
5685     StartSketch "XY", Nothing, 0.0#
5686     p = LocalPoint(0.0#, 0.0#, 0.0#)
5687     q = p
5688     p(0) = p(0) - 0.01#
5689     p(1) = p(1) - 0.015#
5690     q(0) = q(0) + 0.01#
5691     q(1) = q(1) + 0.015#
5692     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5693     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5695     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5696     EndEntity
5697     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5698     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5699     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5701     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5703     doc.SketchManager.InsertSketch True
5704     Set feature = NewestFeature()
5705     Remember "0", feature
5706     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5709     doc.ClearSelection2 True
5710     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5712     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5714     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5715     Remember "1", feature
5716     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5719     doc.ClearSelection2 True
5720     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5721     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5722     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5730     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5733     doc.ClearSelection2 True
5734     StartSketch "XY", Nothing, 0.0#
5735     p = LocalPoint(0.0#, 0.0#, 0.0#)
5736     q = p
5737     p(0) = p(0) - 0.01#
5738     p(1) = p(1) - 0.015#
5739     q(0) = q(0) + 0.01#
5740     q(1) = q(1) + 0.015#
5741     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5742     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5744     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5745     EndEntity
5746     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5747     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5748     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5750     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5752     doc.SketchManager.InsertSketch True
5753     Set feature = NewestFeature()
5754     Remember "0", feature
5755     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5756     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5758     doc.ClearSelection2 True
5759     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5761     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5763     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5764     Remember "1", feature
5765     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5768     doc.ClearSelection2 True
5769     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5770     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5771     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5779     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5782     doc.ClearSelection2 True
5783     StartSketch "XY", Nothing, 0.0#
5784     p = LocalPoint(0.0#, 0.0#, 0.0#)
5785     q = p
5786     p(0) = p(0) - 0.01#
5787     p(1) = p(1) - 0.015#
5788     q(0) = q(0) + 0.01#
5789     q(1) = q(1) + 0.015#
5790     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5791     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5793     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5794     EndEntity
5795     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5796     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5797     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5799     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5801     doc.SketchManager.InsertSketch True
5802     Set feature = NewestFeature()
5803     Remember "0", feature
5804     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5807     doc.ClearSelection2 True
5808     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5810     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5812     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5813     Remember "1", feature
5814     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
5815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5817     doc.ClearSelection2 True
5818     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5820     doc.InsertFeatureShell 0.0015#, False
5821     Set feature = NewestFeature()
5822     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5824     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5825     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5833     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5836     doc.ClearSelection2 True
5837     StartSketch "XY", Nothing, 0.0#
5838     p = LocalPoint(0.0#, 0.0#, 0.0#)
5839     q = p
5840     p(0) = p(0) - 0.01#
5841     p(1) = p(1) - 0.015#
5842     q(0) = q(0) + 0.01#
5843     q(1) = q(1) + 0.015#
5844     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5845     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5847     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5848     EndEntity
5849     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5850     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5851     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5853     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5855     doc.SketchManager.InsertSketch True
5856     Set feature = NewestFeature()
5857     Remember "0", feature
5858     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5861     doc.ClearSelection2 True
5862     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5864     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5866     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5867     Remember "1", feature
5868     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
5869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5871     doc.ClearSelection2 True
5872     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5874     doc.InsertFeatureShell 0.002#, False
5875     Set feature = NewestFeature()
5876     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5878     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5879     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5890     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5893     doc.ClearSelection2 True
5894     StartSketch "XY", Nothing, 0.0#
5895     p = LocalPoint(0.0#, 0.0#, 0.0#)
5896     q = LocalPoint(0.06#, 0.04#, 0.0#)
5897     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5898     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5900     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5901     EndEntity
5902     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5903     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5904     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5906     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5908     doc.SketchManager.InsertSketch True
5909     Set feature = NewestFeature()
5910     Remember "0", feature
5911     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5914     doc.ClearSelection2 True
5915     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5917     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5919     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5920     Remember "1", feature
5921     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5924     doc.ClearSelection2 True
5925     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5926     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5928     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5929     Remember "hole", feature
5930     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5933     doc.ClearSelection2 True
5934     Set axis1 = WorldAxis(1, 0, 0)
5935     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5937     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5939     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5941     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5942     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5944     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5946     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5947     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5958     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5961     doc.ClearSelection2 True
5962     StartSketch "XY", Nothing, 0.0#
5963     p = LocalPoint(0.0#, 0.0#, 0.0#)
5964     q = LocalPoint(0.06#, 0.04#, 0.0#)
5965     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5966     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5968     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5969     EndEntity
5970     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5971     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5972     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5974     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5976     doc.SketchManager.InsertSketch True
5977     Set feature = NewestFeature()
5978     Remember "0", feature
5979     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5982     doc.ClearSelection2 True
5983     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5985     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5987     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5988     Remember "1", feature
5989     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5992     doc.ClearSelection2 True
5993     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5994     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5996     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5997     Remember "hole", feature
5998     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6001     doc.ClearSelection2 True
6002     Set axis1 = WorldAxis(1, 0, 0)
6003     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6005     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6007     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6009     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6010     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6012     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6014     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6015     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6024     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6027     doc.ClearSelection2 True
6028     StartSketch "XY", Nothing, 0.0#
6029     p = LocalPoint(0.0#, 0.0#, 0.0#)
6030     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6031     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6033     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6034     EndEntity
6035     Require segment, "Sketch entity creation failed"
6036     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6038     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6040     doc.SketchManager.InsertSketch True
6041     Set feature = NewestFeature()
6042     Remember "0", feature
6043     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6046     doc.ClearSelection2 True
6047     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6049     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6051     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6052     Remember "1", feature
6053     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6056     doc.ClearSelection2 True
6057     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6058     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6060     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6061     Remember "hole", feature
6062     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6065     doc.ClearSelection2 True
6066     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6068     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6070     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6071     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6073     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6075     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6076     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6085     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6086     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6088     doc.ClearSelection2 True
6089     StartSketch "XY", Nothing, 0.0#
6090     p = LocalPoint(0.0#, 0.0#, 0.0#)
6091     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6092     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6094     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6095     EndEntity
6096     Require segment, "Sketch entity creation failed"
6097     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6099     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6101     doc.SketchManager.InsertSketch True
6102     Set feature = NewestFeature()
6103     Remember "0", feature
6104     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6107     doc.ClearSelection2 True
6108     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6110     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6112     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6113     Remember "1", feature
6114     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6117     doc.ClearSelection2 True
6118     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6119     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6121     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6122     Remember "hole", feature
6123     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6126     doc.ClearSelection2 True
6127     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6129     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6131     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6132     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6134     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6136     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6137     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6145     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6148     doc.ClearSelection2 True
6149     StartSketch "XY", Nothing, 0.0#
6150     p = LocalPoint(0.0#, 0.0#, 0.0#)
6151     q = p
6152     p(0) = p(0) - 0.01#
6153     p(1) = p(1) - 0.015#
6154     q(0) = q(0) + 0.01#
6155     q(1) = q(1) + 0.015#
6156     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6157     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6159     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6160     EndEntity
6161     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6162     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6163     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6165     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6167     doc.SketchManager.InsertSketch True
6168     Set feature = NewestFeature()
6169     Remember "0", feature
6170     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6173     doc.ClearSelection2 True
6174     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6176     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6178     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6179     Remember "1", feature
6180     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6183     doc.ClearSelection2 True
6184     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6185     p = LocalPoint(0.0#, 0.015#, 0.005#)
6186     q = p
6187     p(0) = p(0) - 0.0025#
6188     p(1) = p(1) - 0.0025#
6189     q(0) = q(0) + 0.0025#
6190     q(1) = q(1) + 0.0025#
6191     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6192     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6194     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6195     EndEntity
6196     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6197     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6198     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6202     doc.SketchManager.InsertSketch True
6203     Set feature = NewestFeature()
6204     Remember "boss_profile", feature
6205     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6208     doc.ClearSelection2 True
6209     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6211     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6213     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6214     Remember "boss", feature
6215     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6218     doc.ClearSelection2 True
6219     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6221     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6223     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6224     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6226     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6228     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6229     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6237     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6240     doc.ClearSelection2 True
6241     StartSketch "XY", Nothing, 0.0#
6242     p = LocalPoint(0.0#, 0.0#, 0.0#)
6243     q = p
6244     p(0) = p(0) - 0.01#
6245     p(1) = p(1) - 0.015#
6246     q(0) = q(0) + 0.01#
6247     q(1) = q(1) + 0.015#
6248     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6249     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6251     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6252     EndEntity
6253     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6254     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6255     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6257     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6259     doc.SketchManager.InsertSketch True
6260     Set feature = NewestFeature()
6261     Remember "0", feature
6262     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6265     doc.ClearSelection2 True
6266     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6268     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6270     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6271     Remember "1", feature
6272     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6275     doc.ClearSelection2 True
6276     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6277     p = LocalPoint(0.0#, 0.015#, 0.005#)
6278     q = p
6279     p(0) = p(0) - 0.003#
6280     p(1) = p(1) - 0.0025#
6281     q(0) = q(0) + 0.003#
6282     q(1) = q(1) + 0.0025#
6283     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6284     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6286     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6287     EndEntity
6288     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6289     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6290     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6292     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6294     doc.SketchManager.InsertSketch True
6295     Set feature = NewestFeature()
6296     Remember "boss_profile", feature
6297     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6300     doc.ClearSelection2 True
6301     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6303     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6305     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6306     Remember "boss", feature
6307     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6310     doc.ClearSelection2 True
6311     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6313     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6315     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6316     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6318     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6320     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6321     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6330     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6333     doc.ClearSelection2 True
6334     StartSketch "XY", Nothing, 0.0#
6335     p = LocalPoint(0.0#, 0.0#, 0.0#)
6336     q = LocalPoint(0.03#, 0.0#, 0.0#)
6337     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6338     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6340     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6341     EndEntity
6342     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6344     segment.ConstructionGeometry = False
6345     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6346     p = LocalPoint(0.03#, 0.0#, 0.0#)
6347     q = LocalPoint(0.04#, 0.01#, 0.0#)
6348     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6349     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6350     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6352     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6353     EndEntity
6354     Require segment, "Sketch entity creation failed"
6355     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6356     p = LocalPoint(0.04#, 0.01#, 0.0#)
6357     q = LocalPoint(0.04#, 0.03#, 0.0#)
6358     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6359     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6361     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6362     EndEntity
6363     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6365     segment.ConstructionGeometry = False
6366     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6368     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6370     doc.SketchManager.InsertSketch True
6371     Set feature = NewestFeature()
6372     Remember "path", feature
6373     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6376     doc.ClearSelection2 True
6377     StartSketch "YZ", Nothing, 0.0#
6378     p = LocalPoint(0.0#, 0.0#, 0.0#)
6379     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6380     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6382     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6383     EndEntity
6384     Require segment, "Sketch entity creation failed"
6385     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6387     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6389     doc.SketchManager.InsertSketch True
6390     Set feature = NewestFeature()
6391     Remember "profile", feature
6392     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6395     doc.ClearSelection2 True
6396     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6398     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6399     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6401     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6403     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6404     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6413     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6416     doc.ClearSelection2 True
6417     StartSketch "XY", Nothing, 0.0#
6418     p = LocalPoint(0.0#, 0.0#, 0.0#)
6419     q = LocalPoint(0.03#, 0.0#, 0.0#)
6420     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6421     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6423     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6424     EndEntity
6425     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6427     segment.ConstructionGeometry = False
6428     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6429     p = LocalPoint(0.03#, 0.0#, 0.0#)
6430     q = LocalPoint(0.04#, 0.01#, 0.0#)
6431     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6432     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6433     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6435     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6436     EndEntity
6437     Require segment, "Sketch entity creation failed"
6438     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6439     p = LocalPoint(0.04#, 0.01#, 0.0#)
6440     q = LocalPoint(0.04#, 0.03#, 0.0#)
6441     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6442     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6444     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6445     EndEntity
6446     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6448     segment.ConstructionGeometry = False
6449     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6451     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6453     doc.SketchManager.InsertSketch True
6454     Set feature = NewestFeature()
6455     Remember "path", feature
6456     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6459     doc.ClearSelection2 True
6460     StartSketch "YZ", Nothing, 0.0#
6461     p = LocalPoint(0.0#, 0.0#, 0.0#)
6462     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6463     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6465     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6466     EndEntity
6467     Require segment, "Sketch entity creation failed"
6468     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6470     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6472     doc.SketchManager.InsertSketch True
6473     Set feature = NewestFeature()
6474     Remember "profile", feature
6475     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6478     doc.ClearSelection2 True
6479     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6481     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6482     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6484     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6486     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6487     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6496     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6499     doc.ClearSelection2 True
6500     StartSketch "XY", Nothing, 0.0#
6501     p = LocalPoint(0.0#, 0.0#, 0.0#)
6502     q = p
6503     p(0) = p(0) - 0.01#
6504     p(1) = p(1) - 0.01#
6505     q(0) = q(0) + 0.01#
6506     q(1) = q(1) + 0.01#
6507     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6508     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6510     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6511     EndEntity
6512     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6513     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6514     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6516     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6518     doc.SketchManager.InsertSketch True
6519     Set feature = NewestFeature()
6520     Remember "bottom", feature
6521     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6524     doc.ClearSelection2 True
6525     StartSketch "XY", Nothing, 0.03#
6526     p = LocalPoint(0.0#, 0.0#, 0.03#)
6527     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6528     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6530     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6531     EndEntity
6532     Require segment, "Sketch entity creation failed"
6533     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6535     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6537     doc.SketchManager.InsertSketch True
6538     Set feature = NewestFeature()
6539     Remember "top", feature
6540     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6543     doc.ClearSelection2 True
6544     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6546     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6547     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6549     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6551     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6552     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6561     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6564     doc.ClearSelection2 True
6565     StartSketch "XY", Nothing, 0.0#
6566     p = LocalPoint(0.0#, 0.0#, 0.0#)
6567     q = p
6568     p(0) = p(0) - 0.01#
6569     p(1) = p(1) - 0.01#
6570     q(0) = q(0) + 0.01#
6571     q(1) = q(1) + 0.01#
6572     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6573     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6575     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6576     EndEntity
6577     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6578     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6579     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6581     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6583     doc.SketchManager.InsertSketch True
6584     Set feature = NewestFeature()
6585     Remember "bottom", feature
6586     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6587     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6589     doc.ClearSelection2 True
6590     StartSketch "XY", Nothing, 0.04#
6591     p = LocalPoint(0.0#, 0.0#, 0.04#)
6592     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6593     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6595     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6596     EndEntity
6597     Require segment, "Sketch entity creation failed"
6598     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6600     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6602     doc.SketchManager.InsertSketch True
6603     Set feature = NewestFeature()
6604     Remember "top", feature
6605     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6608     doc.ClearSelection2 True
6609     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6611     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6612     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6614     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6616     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6617     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6626     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6629     doc.ClearSelection2 True
6630     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6632     Set feature = doc.FirstFeature()
6633     Remember "0", feature
6634     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6637     doc.ClearSelection2 True
6638     StartSketch "XY", Nothing, 0.0#
6639     p = LocalPoint(0.0#, 0.0#, 0.0#)
6640     q = p
6641     p(0) = p(0) - 0.01#
6642     p(1) = p(1) - 0.015#
6643     q(0) = q(0) + 0.01#
6644     q(1) = q(1) + 0.015#
6645     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6646     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6648     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6649     EndEntity
6650     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6651     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6652     Set widthDimension = lastDimension
6653     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6655     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6657     doc.SketchManager.InsertSketch True
6658     Set feature = NewestFeature()
6659     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6660     Set widthDimension = Nothing
6661     Remember "1", feature
6662     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6665     doc.ClearSelection2 True
6666     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6668     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6670     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6671     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6673     Set display = feature.GetFirstDisplayDimension()
6674     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6676     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6677     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6686     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6689     doc.ClearSelection2 True
6690     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6692     Set feature = doc.FirstFeature()
6693     Remember "0", feature
6694     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6697     doc.ClearSelection2 True
6698     StartSketch "XY", Nothing, 0.0#
6699     p = LocalPoint(0.0#, 0.0#, 0.0#)
6700     q = p
6701     p(0) = p(0) - 0.0125#
6702     p(1) = p(1) - 0.015#
6703     q(0) = q(0) + 0.0125#
6704     q(1) = q(1) + 0.015#
6705     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6706     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6708     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6709     EndEntity
6710     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6711     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6712     Set widthDimension = lastDimension
6713     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6715     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6717     doc.SketchManager.InsertSketch True
6718     Set feature = NewestFeature()
6719     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6720     Set widthDimension = Nothing
6721     Remember "1", feature
6722     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6725     doc.ClearSelection2 True
6726     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6728     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6730     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6731     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6733     Set display = feature.GetFirstDisplayDimension()
6734     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6736     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6737     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6744     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6747     doc.ClearSelection2 True
6748     StartSketch "XY", Nothing, 0.015#
6749     p = LocalPoint(0.0#, 0.0#, 0.015#)
6750     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6751     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6753     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6754     EndEntity
6755     Require segment, "Sketch entity creation failed"
6756     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6758     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6760     doc.SketchManager.InsertSketch True
6761     Set feature = NewestFeature()
6762     Remember "0", feature
6763     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6766     doc.ClearSelection2 True
6767     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6769     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6771     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6772     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6779     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6782     doc.ClearSelection2 True
6783     StartSketch "XY", Nothing, 0.02#
6784     p = LocalPoint(0.0#, 0.0#, 0.02#)
6785     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6786     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6788     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6789     EndEntity
6790     Require segment, "Sketch entity creation failed"
6791     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6793     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6795     doc.SketchManager.InsertSketch True
6796     Set feature = NewestFeature()
6797     Remember "0", feature
6798     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6801     doc.ClearSelection2 True
6802     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6804     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6806     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6807     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6815     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6818     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6820     doc.SketchManager.Insert3DSketch True
6821     p = Array(0.0#, 0.0#, 0.0#)
6822     q = Array(0.02#, 0.0#, 0.0#)
6823     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6824     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6826     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6827     EndEntity
6828     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6830     segment.ConstructionGeometry = False
6831     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6832     p = Array(0.02#, 0.0#, 0.0#)
6833     q = Array(0.02#, 0.02#, 0.01#)
6834     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6835     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6837     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6838     EndEntity
6839     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6841     segment.ConstructionGeometry = False
6842     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6844     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6846     doc.SketchManager.Insert3DSketch True
6847     Set feature = NewestFeature()
6848     Remember "path", feature
6849     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6852     doc.ClearSelection2 True
6853     StartSketch "YZ", Nothing, 0.0#
6854     p = LocalPoint(0.0#, 0.0#, 0.0#)
6855     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6856     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6858     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6859     EndEntity
6860     Require segment, "Sketch entity creation failed"
6861     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6863     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6865     doc.SketchManager.InsertSketch True
6866     Set feature = NewestFeature()
6867     Remember "profile", feature
6868     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6871     doc.ClearSelection2 True
6872     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6874     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6875     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6877     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6879     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6880     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6888     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6891     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6893     doc.SketchManager.Insert3DSketch True
6894     p = Array(0.0#, 0.0#, 0.0#)
6895     q = Array(0.02#, 0.0#, 0.0#)
6896     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6897     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6899     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6900     EndEntity
6901     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6903     segment.ConstructionGeometry = False
6904     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6905     p = Array(0.02#, 0.0#, 0.0#)
6906     q = Array(0.02#, 0.02#, 0.015#)
6907     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6908     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6910     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6911     EndEntity
6912     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6914     segment.ConstructionGeometry = False
6915     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6917     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6919     doc.SketchManager.Insert3DSketch True
6920     Set feature = NewestFeature()
6921     Remember "path", feature
6922     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6923     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6925     doc.ClearSelection2 True
6926     StartSketch "YZ", Nothing, 0.0#
6927     p = LocalPoint(0.0#, 0.0#, 0.0#)
6928     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6929     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6931     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6932     EndEntity
6933     Require segment, "Sketch entity creation failed"
6934     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6936     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6938     doc.SketchManager.InsertSketch True
6939     Set feature = NewestFeature()
6940     Remember "profile", feature
6941     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6944     doc.ClearSelection2 True
6945     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6947     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6948     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6950     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6952     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6953     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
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
6997     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6998     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7000     doc.ClearSelection2 True
7001     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7003     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7005     doc.GraphicsRedraw2
7006     Set feature = lastFeature
7007     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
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
7051     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7054     doc.ClearSelection2 True
7055     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7057     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7059     doc.GraphicsRedraw2
7060     Set feature = lastFeature
7061     Remember "2", feature
7062     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7065     doc.ClearSelection2 True
7066     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7068     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7070     doc.GraphicsRedraw2
7071     Set feature = lastFeature
7072     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7079     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7080     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7082     doc.ClearSelection2 True
7083     StartSketch "XY", Nothing, 0.0#
7084     p = LocalPoint(0.0#, 0.0#, 0.0#)
7085     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7086     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7088     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7089     EndEntity
7090     Require segment, "Sketch entity creation failed"
7091     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7093     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7095     doc.SketchManager.InsertSketch True
7096     Set feature = NewestFeature()
7097     Remember "0", feature
7098     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7101     doc.ClearSelection2 True
7102     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7104     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7106     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7107     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7115     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7118     doc.ClearSelection2 True
7119     StartSketch "XY", Nothing, 0.0#
7120     p = LocalPoint(0.0#, 0.0#, 0.0#)
7121     q = LocalPoint(0.1#, 0.06#, 0.0#)
7122     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7123     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7125     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7126     EndEntity
7127     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7128     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7129     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7131     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7133     doc.SketchManager.InsertSketch True
7134     Set feature = NewestFeature()
7135     Remember "0", feature
7136     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7139     doc.ClearSelection2 True
7140     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7141     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7149     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7152     doc.ClearSelection2 True
7153     StartSketch "XY", Nothing, 0.0#
7154     p = LocalPoint(0.0#, 0.0#, 0.0#)
7155     q = LocalPoint(0.1#, 0.06#, 0.0#)
7156     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7157     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7159     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7160     EndEntity
7161     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7162     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7163     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7165     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7167     doc.SketchManager.InsertSketch True
7168     Set feature = NewestFeature()
7169     Remember "0", feature
7170     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7173     doc.ClearSelection2 True
7174     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7175     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7184     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7187     doc.ClearSelection2 True
7188     StartSketch "XY", Nothing, 0.0#
7189     p = LocalPoint(0.0#, 0.0#, 0.0#)
7190     q = LocalPoint(0.1#, 0.06#, 0.0#)
7191     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7192     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7194     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7195     EndEntity
7196     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7197     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7198     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7202     doc.SketchManager.InsertSketch True
7203     Set feature = NewestFeature()
7204     Remember "0", feature
7205     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7208     doc.ClearSelection2 True
7209     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7210     Remember "1", feature
7211     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7214     doc.ClearSelection2 True
7215     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7216     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7217     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7226     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7229     doc.ClearSelection2 True
7230     StartSketch "XY", Nothing, 0.0#
7231     p = LocalPoint(0.0#, 0.0#, 0.0#)
7232     q = LocalPoint(0.1#, 0.06#, 0.0#)
7233     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7234     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7236     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7237     EndEntity
7238     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7239     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7240     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7242     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7244     doc.SketchManager.InsertSketch True
7245     Set feature = NewestFeature()
7246     Remember "0", feature
7247     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7250     doc.ClearSelection2 True
7251     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7252     Remember "1", feature
7253     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7256     doc.ClearSelection2 True
7257     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7258     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7259     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7268     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7271     doc.ClearSelection2 True
7272     StartSketch "XY", Nothing, 0.0#
7273     p = LocalPoint(0.0#, 0.0#, 0.0#)
7274     q = LocalPoint(0.1#, 0.06#, 0.0#)
7275     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7276     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7278     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7279     EndEntity
7280     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7281     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7282     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7284     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7286     doc.SketchManager.InsertSketch True
7287     Set feature = NewestFeature()
7288     Remember "0", feature
7289     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7292     doc.ClearSelection2 True
7293     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7294     Remember "1", feature
7295     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7298     doc.ClearSelection2 True
7299     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7300     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7301     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7310     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7313     doc.ClearSelection2 True
7314     StartSketch "XY", Nothing, 0.0#
7315     p = LocalPoint(0.0#, 0.0#, 0.0#)
7316     q = LocalPoint(0.1#, 0.06#, 0.0#)
7317     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7318     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7320     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7321     EndEntity
7322     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7323     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7324     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7326     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7328     doc.SketchManager.InsertSketch True
7329     Set feature = NewestFeature()
7330     Remember "0", feature
7331     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7334     doc.ClearSelection2 True
7335     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7336     Remember "1", feature
7337     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7340     doc.ClearSelection2 True
7341     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7342     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7343     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7352     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7355     doc.ClearSelection2 True
7356     StartSketch "XY", Nothing, 0.0#
7357     p = LocalPoint(0.0#, 0.0#, 0.0#)
7358     q = LocalPoint(0.1#, 0.06#, 0.0#)
7359     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7360     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7362     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7363     EndEntity
7364     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7365     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7366     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7368     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7370     doc.SketchManager.InsertSketch True
7371     Set feature = NewestFeature()
7372     Remember "0", feature
7373     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7376     doc.ClearSelection2 True
7377     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7378     Remember "1", feature
7379     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7382     doc.ClearSelection2 True
7383     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7384     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7385     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7395     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7398     doc.ClearSelection2 True
7399     StartSketch "XY", Nothing, 0.0#
7400     p = LocalPoint(0.0#, 0.0#, 0.0#)
7401     q = LocalPoint(0.1#, 0.06#, 0.0#)
7402     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7403     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7405     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7406     EndEntity
7407     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7408     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7409     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7411     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7413     doc.SketchManager.InsertSketch True
7414     Set feature = NewestFeature()
7415     Remember "0", feature
7416     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7417     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7419     doc.ClearSelection2 True
7420     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7421     Remember "1", feature
7422     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7425     doc.ClearSelection2 True
7426     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7427     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7428     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7429     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7439     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7440     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7442     doc.ClearSelection2 True
7443     StartSketch "XY", Nothing, 0.0#
7444     p = LocalPoint(0.0#, 0.0#, 0.0#)
7445     q = LocalPoint(0.1#, 0.06#, 0.0#)
7446     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7447     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7449     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7450     EndEntity
7451     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7452     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7453     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7455     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7457     doc.SketchManager.InsertSketch True
7458     Set feature = NewestFeature()
7459     Remember "0", feature
7460     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7463     doc.ClearSelection2 True
7464     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7465     Remember "1", feature
7466     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7469     doc.ClearSelection2 True
7470     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7471     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7472     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7473     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7482     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7483     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7485     doc.ClearSelection2 True
7486     StartSketch "XY", Nothing, 0.0#
7487     p = LocalPoint(0.0#, 0.0#, 0.0#)
7488     q = LocalPoint(0.1#, 0.06#, 0.0#)
7489     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7490     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7492     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7493     EndEntity
7494     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7495     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7496     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7498     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7500     doc.SketchManager.InsertSketch True
7501     Set feature = NewestFeature()
7502     Remember "0", feature
7503     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7504     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7506     doc.ClearSelection2 True
7507     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7508     Remember "1", feature
7509     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7512     doc.ClearSelection2 True
7513     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7514     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7515     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7528     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7531     doc.ClearSelection2 True
7532     StartSketch "XY", Nothing, 0.0#
7533     p = LocalPoint(0.0#, 0.0#, 0.0#)
7534     q = LocalPoint(0.1#, 0.06#, 0.0#)
7535     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7536     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7538     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7539     EndEntity
7540     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7541     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7542     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7544     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7546     doc.SketchManager.InsertSketch True
7547     Set feature = NewestFeature()
7548     Remember "0", feature
7549     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7552     doc.ClearSelection2 True
7553     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7554     Remember "1", feature
7555     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7558     doc.ClearSelection2 True
7559     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7560     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7561     Set flangeEdges(0) = segment
7562     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7563     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7564     Set flangeEdges(1) = segment
7565     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7566     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7567     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7568     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7577     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7580     doc.ClearSelection2 True
7581     StartSketch "XY", Nothing, 0.0#
7582     p = LocalPoint(0.0#, 0.0#, 0.0#)
7583     q = LocalPoint(0.1#, 0.06#, 0.0#)
7584     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7585     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7587     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7588     EndEntity
7589     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7590     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7591     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7593     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7595     doc.SketchManager.InsertSketch True
7596     Set feature = NewestFeature()
7597     Remember "0", feature
7598     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7601     doc.ClearSelection2 True
7602     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7603     Remember "1", feature
7604     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7607     doc.ClearSelection2 True
7608     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7609     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7610     Set flangeEdges(0) = segment
7611     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7612     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7613     Set flangeEdges(1) = segment
7614     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7615     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7616     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7617     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7626     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7629     doc.ClearSelection2 True
7630     StartSketch "XY", Nothing, 0.0#
7631     p = LocalPoint(0.0#, 0.0#, 0.0#)
7632     q = LocalPoint(0.1#, 0.06#, 0.0#)
7633     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7634     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7636     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7637     EndEntity
7638     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7639     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7640     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7642     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7644     doc.SketchManager.InsertSketch True
7645     Set feature = NewestFeature()
7646     Remember "0", feature
7647     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7650     doc.ClearSelection2 True
7651     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7652     Remember "1", feature
7653     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7656     doc.ClearSelection2 True
7657     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7658     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7659     Set flangeEdges(0) = segment
7660     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7661     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7662     Set flangeEdges(1) = segment
7663     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7664     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7665     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7666     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7675     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7678     doc.ClearSelection2 True
7679     StartSketch "XY", Nothing, 0.0#
7680     p = LocalPoint(0.0#, 0.0#, 0.0#)
7681     q = LocalPoint(0.1#, 0.06#, 0.0#)
7682     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7683     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7685     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7686     EndEntity
7687     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7688     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7689     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7691     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7693     doc.SketchManager.InsertSketch True
7694     Set feature = NewestFeature()
7695     Remember "0", feature
7696     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7697     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7699     doc.ClearSelection2 True
7700     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7701     Remember "1", feature
7702     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7705     doc.ClearSelection2 True
7706     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7707     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7708     Set flangeEdges(0) = segment
7709     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7710     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7711     Set flangeEdges(1) = segment
7712     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7713     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7714     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7715     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7724     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7727     doc.ClearSelection2 True
7728     StartSketch "XY", Nothing, 0.0#
7729     p = LocalPoint(0.0#, 0.0#, 0.0#)
7730     q = LocalPoint(0.1#, 0.06#, 0.0#)
7731     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7732     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7734     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7735     EndEntity
7736     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7737     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7738     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7740     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7742     doc.SketchManager.InsertSketch True
7743     Set feature = NewestFeature()
7744     Remember "0", feature
7745     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7748     doc.ClearSelection2 True
7749     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7750     Remember "1", feature
7751     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7754     doc.ClearSelection2 True
7755     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7756     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7757     Set flangeEdges(0) = segment
7758     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7759     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7760     Set flangeEdges(1) = segment
7761     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7762     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7763     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7764     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7773     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7776     doc.ClearSelection2 True
7777     StartSketch "XY", Nothing, 0.0#
7778     p = LocalPoint(0.0#, 0.0#, 0.0#)
7779     q = LocalPoint(0.1#, 0.06#, 0.0#)
7780     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7781     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7783     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7784     EndEntity
7785     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7786     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7787     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7789     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7791     doc.SketchManager.InsertSketch True
7792     Set feature = NewestFeature()
7793     Remember "0", feature
7794     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7795     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7797     doc.ClearSelection2 True
7798     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7799     Remember "1", feature
7800     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7803     doc.ClearSelection2 True
7804     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7805     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7806     Set flangeEdges(0) = segment
7807     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7808     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7809     Set flangeEdges(1) = segment
7810     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7811     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
7812     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7813     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7822     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7825     doc.ClearSelection2 True
7826     StartSketch "XY", Nothing, 0.0#
7827     p = LocalPoint(0.0#, 0.0#, 0.0#)
7828     q = LocalPoint(0.1#, 0.06#, 0.0#)
7829     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7830     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7832     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7833     EndEntity
7834     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7835     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7836     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7838     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7840     doc.SketchManager.InsertSketch True
7841     Set feature = NewestFeature()
7842     Remember "0", feature
7843     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7846     doc.ClearSelection2 True
7847     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7848     Remember "1", feature
7849     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7852     doc.ClearSelection2 True
7853     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7854     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7855     Remember "2", feature
7856     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7857     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7859     doc.ClearSelection2 True
7860     p = Array(0.05#, 0.06#, 0.022#)
7861     p(2) = FlangeTop(p(2), 2, 1)
7862     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
7863     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7872     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7875     doc.ClearSelection2 True
7876     StartSketch "XY", Nothing, 0.0#
7877     p = LocalPoint(0.0#, 0.0#, 0.0#)
7878     q = LocalPoint(0.1#, 0.06#, 0.0#)
7879     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7880     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7882     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7883     EndEntity
7884     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7885     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7886     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7888     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7890     doc.SketchManager.InsertSketch True
7891     Set feature = NewestFeature()
7892     Remember "0", feature
7893     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7896     doc.ClearSelection2 True
7897     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7898     Remember "1", feature
7899     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7902     doc.ClearSelection2 True
7903     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7904     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7905     Remember "2", feature
7906     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7907     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7909     doc.ClearSelection2 True
7910     p = Array(0.05#, 0.06#, 0.022#)
7911     p(2) = FlangeTop(p(2), 2, 1)
7912     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
7913     Remember "3", feature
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
7934     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7937     doc.ClearSelection2 True
7938     StartSketch "XY", Nothing, 0.0#
7939     p = LocalPoint(0.0#, 0.0#, 0.0#)
7940     q = LocalPoint(0.1#, 0.06#, 0.0#)
7941     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7942     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7944     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7945     EndEntity
7946     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7947     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7948     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7950     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7952     doc.SketchManager.InsertSketch True
7953     Set feature = NewestFeature()
7954     Remember "0", feature
7955     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7956     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7958     doc.ClearSelection2 True
7959     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7960     Remember "1", feature
7961     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7964     doc.ClearSelection2 True
7965     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7966     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7967     Remember "2", feature
7968     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7971     doc.ClearSelection2 True
7972     p = Array(0.05#, 0.06#, 0.022#)
7973     p(2) = FlangeTop(p(2), 2, 1)
7974     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
7975     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7984     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7985     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7987     doc.ClearSelection2 True
7988     StartSketch "XY", Nothing, 0.0#
7989     p = LocalPoint(0.0#, 0.0#, 0.0#)
7990     q = LocalPoint(0.1#, 0.06#, 0.0#)
7991     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7992     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7994     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7995     EndEntity
7996     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7997     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7998     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8000     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8002     doc.SketchManager.InsertSketch True
8003     Set feature = NewestFeature()
8004     Remember "0", feature
8005     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8008     doc.ClearSelection2 True
8009     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8010     Remember "1", feature
8011     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8014     doc.ClearSelection2 True
8015     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8016     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8017     Remember "2", feature
8018     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8019     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8021     doc.ClearSelection2 True
8022     p = Array(0.05#, 0.06#, 0.022#)
8023     p(2) = FlangeTop(p(2), 2, 1)
8024     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8025     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8034     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8037     doc.ClearSelection2 True
8038     StartSketch "XY", Nothing, 0.0#
8039     p = LocalPoint(0.0#, 0.0#, 0.0#)
8040     q = LocalPoint(0.1#, 0.06#, 0.0#)
8041     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8042     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8044     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8045     EndEntity
8046     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8047     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8048     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8050     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8052     doc.SketchManager.InsertSketch True
8053     Set feature = NewestFeature()
8054     Remember "0", feature
8055     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8058     doc.ClearSelection2 True
8059     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8060     Remember "1", feature
8061     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8064     doc.ClearSelection2 True
8065     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8066     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8067     Set flangeEdges(0) = segment
8068     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8069     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8070     Set flangeEdges(1) = segment
8071     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8072     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8073     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8074     Remember "2", feature
8075     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8076     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8078     doc.ClearSelection2 True
8079     Set feature = FoldedFlatPattern()
8080     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8089     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8090     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8092     doc.ClearSelection2 True
8093     StartSketch "XY", Nothing, 0.0#
8094     p = LocalPoint(0.0#, 0.0#, 0.0#)
8095     q = LocalPoint(0.1#, 0.06#, 0.0#)
8096     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8097     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8099     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8100     EndEntity
8101     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8102     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8103     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8105     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8107     doc.SketchManager.InsertSketch True
8108     Set feature = NewestFeature()
8109     Remember "0", feature
8110     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8111     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8113     doc.ClearSelection2 True
8114     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8115     Remember "1", feature
8116     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8119     doc.ClearSelection2 True
8120     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8121     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8122     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8131     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8132     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8134     doc.ClearSelection2 True
8135     StartSketch "XY", Nothing, 0.0#
8136     p = LocalPoint(0.0#, 0.0#, 0.0#)
8137     q = LocalPoint(0.1#, 0.06#, 0.0#)
8138     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8139     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8141     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8142     EndEntity
8143     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8144     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8145     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8147     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8149     doc.SketchManager.InsertSketch True
8150     Set feature = NewestFeature()
8151     Remember "0", feature
8152     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8153     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8155     doc.ClearSelection2 True
8156     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8157     Remember "1", feature
8158     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8159     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8161     doc.ClearSelection2 True
8162     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8163     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8164     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8173     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8176     doc.ClearSelection2 True
8177     StartSketch "XY", Nothing, 0.0#
8178     p = LocalPoint(0.0#, 0.0#, 0.0#)
8179     q = LocalPoint(0.1#, 0.06#, 0.0#)
8180     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8181     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8183     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8184     EndEntity
8185     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8186     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8187     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8189     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8191     doc.SketchManager.InsertSketch True
8192     Set feature = NewestFeature()
8193     Remember "0", feature
8194     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8195     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8197     doc.ClearSelection2 True
8198     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8199     Remember "1", feature
8200     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8201     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8203     doc.ClearSelection2 True
8204     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8205     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8206     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8215     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8218     doc.ClearSelection2 True
8219     StartSketch "XY", Nothing, 0.0#
8220     p = LocalPoint(0.0#, 0.0#, 0.0#)
8221     q = LocalPoint(0.1#, 0.06#, 0.0#)
8222     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8223     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8225     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8226     EndEntity
8227     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8228     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8229     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8231     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8233     doc.SketchManager.InsertSketch True
8234     Set feature = NewestFeature()
8235     Remember "0", feature
8236     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8239     doc.ClearSelection2 True
8240     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8241     Remember "1", feature
8242     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8245     doc.ClearSelection2 True
8246     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8247     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8248     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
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
8283     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8286     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8288     doc.ClearSelection2 True
8289     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8290     Set feature = BreakCornerFeature(0.003#)
8291     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8299     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8302     doc.ClearSelection2 True
8303     StartSketch "XY", Nothing, 0.0#
8304     p = LocalPoint(0.0#, 0.0#, 0.0#)
8305     q = LocalPoint(0.1#, 0.06#, 0.0#)
8306     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8307     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8309     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8310     EndEntity
8311     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8312     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8313     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8315     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8317     doc.SketchManager.InsertSketch True
8318     Set feature = NewestFeature()
8319     Remember "0", feature
8320     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8321     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8323     doc.ClearSelection2 True
8324     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8325     Remember "1", feature
8326     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8329     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8331     doc.ClearSelection2 True
8332     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8333     Set feature = BreakCornerFeature(0.005#)
8334     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8342     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8345     doc.ClearSelection2 True
8346     StartSketch "XY", Nothing, 0.0#
8347     p = LocalPoint(0.0#, 0.0#, 0.0#)
8348     q = LocalPoint(0.1#, 0.06#, 0.0#)
8349     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8350     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8352     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8353     EndEntity
8354     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8355     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8356     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8358     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8360     doc.SketchManager.InsertSketch True
8361     Set feature = NewestFeature()
8362     Remember "0", feature
8363     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8366     doc.ClearSelection2 True
8367     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8368     Remember "1", feature
8369     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8370     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8372     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8374     doc.ClearSelection2 True
8375     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8376     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8377     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8378     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8379     Set feature = BreakCornerFeature(0.003#)
8380     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8389     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8392     doc.ClearSelection2 True
8393     StartSketch "XY", Nothing, 0.0#
8394     p = LocalPoint(0.0#, 0.0#, 0.0#)
8395     q = LocalPoint(0.1#, 0.06#, 0.0#)
8396     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8397     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8399     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8400     EndEntity
8401     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8402     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8403     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8405     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8407     doc.SketchManager.InsertSketch True
8408     Set feature = NewestFeature()
8409     Remember "0", feature
8410     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8411     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8413     doc.ClearSelection2 True
8414     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8415     Remember "1", feature
8416     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8417     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8419     doc.ClearSelection2 True
8420     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8421     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8423     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8424     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8435     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8438     doc.ClearSelection2 True
8439     StartSketch "XY", Nothing, 0.0#
8440     p = LocalPoint(0.0#, 0.0#, 0.0#)
8441     q = LocalPoint(0.1#, 0.06#, 0.0#)
8442     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8443     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8445     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8446     EndEntity
8447     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8448     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8449     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8451     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8453     doc.SketchManager.InsertSketch True
8454     Set feature = NewestFeature()
8455     Remember "0", feature
8456     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8459     doc.ClearSelection2 True
8460     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8461     Remember "1", feature
8462     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8465     doc.ClearSelection2 True
8466     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8467     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8469     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8470     Remember "hole", feature
8471     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8474     doc.ClearSelection2 True
8475     Set axis1 = WorldAxis(1, 0, 0)
8476     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8478     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8480     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8482     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8483     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8485     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8487     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8488     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8499     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8502     doc.ClearSelection2 True
8503     StartSketch "XY", Nothing, 0.0#
8504     p = LocalPoint(0.0#, 0.0#, 0.0#)
8505     q = LocalPoint(0.1#, 0.06#, 0.0#)
8506     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8507     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8509     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8510     EndEntity
8511     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8512     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8513     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8515     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8517     doc.SketchManager.InsertSketch True
8518     Set feature = NewestFeature()
8519     Remember "0", feature
8520     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8523     doc.ClearSelection2 True
8524     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8525     Remember "1", feature
8526     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8529     doc.ClearSelection2 True
8530     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8531     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8533     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8534     Remember "hole", feature
8535     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8538     doc.ClearSelection2 True
8539     Set axis1 = WorldAxis(1, 0, 0)
8540     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8542     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8544     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8546     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8547     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8549     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8551     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8552     Remember "pattern", feature
8553     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8556     doc.ClearSelection2 True
8557     Set feature = ReferencePlane("YZ", 0.05#)
8558     Remember "4", feature
8559     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8562     doc.ClearSelection2 True
8563     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8565     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8567     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8568     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8570     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8571     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8573     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8575     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8576     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8587     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8590     doc.ClearSelection2 True
8591     StartSketch "XY", Nothing, 0.0#
8592     p = LocalPoint(0.0#, 0.0#, 0.0#)
8593     q = LocalPoint(0.1#, 0.06#, 0.0#)
8594     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8595     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8597     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8598     EndEntity
8599     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8600     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8601     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8603     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8605     doc.SketchManager.InsertSketch True
8606     Set feature = NewestFeature()
8607     Remember "0", feature
8608     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8609     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8611     doc.ClearSelection2 True
8612     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8613     Remember "1", feature
8614     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8617     doc.ClearSelection2 True
8618     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8619     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8621     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8622     Remember "hole", feature
8623     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8626     doc.ClearSelection2 True
8627     Set axis1 = WorldAxis(1, 0, 0)
8628     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8630     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8632     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8634     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8635     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8637     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8639     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8640     Remember "pattern", feature
8641     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8644     doc.ClearSelection2 True
8645     Set feature = ReferencePlane("YZ", 0.05#)
8646     Remember "4", feature
8647     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8650     doc.ClearSelection2 True
8651     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8653     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8655     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8656     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8658     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8659     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8661     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8663     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8664     Remember "5", feature
8665     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8668     doc.ClearSelection2 True
8669     Set feature = FoldedFlatPattern()
8670     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8676     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8679     doc.ClearSelection2 True
8680     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8681     Set feature = InsertComponent("P01a", "block", transform, True)
8682     Remember "0", feature
8683     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8684     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8686     doc.ClearSelection2 True
8687     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8688     Set feature = InsertComponent("P02a", "ring", transform, False)
8689     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
8695     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8698     doc.ClearSelection2 True
8699     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8700     Set feature = InsertComponent("P01a", "block", transform, True)
8701     Remember "0", feature
8702     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8705     doc.ClearSelection2 True
8706     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8707     Set feature = InsertComponent("P02a", "ring", transform, False)
8708     Remember "1", feature
8709     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8712     doc.ClearSelection2 True
8713     Set feature = components("block")
8714     Ground feature, False
8715     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8721     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8724     doc.ClearSelection2 True
8725     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8726     Set feature = InsertComponent("P01a", "block", transform, True)
8727     Remember "0", feature
8728     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8731     doc.ClearSelection2 True
8732     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8733     Set feature = InsertComponent("P02a", "ring", transform, False)
8734     Remember "1", feature
8735     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8738     doc.ClearSelection2 True
8739     Set feature = components("ring")
8740     Ground feature, True
8741     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8747     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8750     doc.ClearSelection2 True
8751     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8752     Set feature = InsertComponent("P01a", "block", transform, True)
8753     Remember "0", feature
8754     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8755     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8757     doc.ClearSelection2 True
8758     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8759     Set feature = InsertComponent("P02a", "ring", transform, False)
8760     Remember "1", feature
8761     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8762     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8764     doc.ClearSelection2 True
8765     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8767     feature.Visible = 0
8768     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8774     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8775     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8777     doc.ClearSelection2 True
8778     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8779     Set feature = InsertComponent("P01a", "block", transform, True)
8780     Remember "0", feature
8781     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8782     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8784     doc.ClearSelection2 True
8785     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8786     Set feature = InsertComponent("P02a", "ring", transform, False)
8787     Remember "1", feature
8788     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8791     doc.ClearSelection2 True
8792     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
8794     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
8795     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
8801     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8804     doc.ClearSelection2 True
8805     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8806     Set feature = InsertComponent("P01a", "block", transform, True)
8807     Remember "0", feature
8808     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8809     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8811     doc.ClearSelection2 True
8812     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8813     Set feature = InsertComponent("P02a", "ring", transform, False)
8814     Remember "1", feature
8815     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8818     doc.ClearSelection2 True
8819     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8821     doc.ClearSelection2 True
8822     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8823     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8824     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8825     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
8831     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8834     doc.ClearSelection2 True
8835     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8836     Set feature = InsertComponent("P01a", "block", transform, True)
8837     Remember "0", feature
8838     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8839     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8841     doc.ClearSelection2 True
8842     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8843     Set feature = InsertComponent("P02a", "ring", transform, False)
8844     Remember "1", feature
8845     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8848     doc.ClearSelection2 True
8849     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8851     doc.ClearSelection2 True
8852     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8853     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8854     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8855     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
8861     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8864     doc.ClearSelection2 True
8865     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8866     Set feature = InsertComponent("P01a", "block", transform, True)
8867     Remember "0", feature
8868     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8871     doc.ClearSelection2 True
8872     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8873     Set feature = InsertComponent("P02a", "ring", transform, False)
8874     Remember "1", feature
8875     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8876     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8878     doc.ClearSelection2 True
8879     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8881     doc.ClearSelection2 True
8882     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8883     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8884     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8885     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
8891     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8892     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8894     doc.ClearSelection2 True
8895     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8896     Set feature = InsertComponent("P01a", "block", transform, True)
8897     Remember "0", feature
8898     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8901     doc.ClearSelection2 True
8902     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8903     Set feature = InsertComponent("P02a", "ring", transform, False)
8904     Remember "1", feature
8905     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8908     doc.ClearSelection2 True
8909     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8911     doc.ClearSelection2 True
8912     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8913     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8914     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8915     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
8921     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8924     doc.ClearSelection2 True
8925     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8926     Set feature = InsertComponent("P01a", "block", transform, True)
8927     Remember "0", feature
8928     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8931     doc.ClearSelection2 True
8932     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8933     Set feature = InsertComponent("P02a", "ring", transform, False)
8934     Remember "1", feature
8935     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8938     doc.ClearSelection2 True
8939     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8941     doc.ClearSelection2 True
8942     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8943     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8944     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
8945     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
8951     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8954     doc.ClearSelection2 True
8955     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8956     Set feature = InsertComponent("P01a", "block", transform, True)
8957     Remember "0", feature
8958     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8961     doc.ClearSelection2 True
8962     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8963     Set feature = InsertComponent("P02a", "ring", transform, False)
8964     Remember "1", feature
8965     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8966     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8968     doc.ClearSelection2 True
8969     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8971     doc.ClearSelection2 True
8972     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8973     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8974     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
8975     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
8981     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8984     doc.ClearSelection2 True
8985     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8986     Set feature = InsertComponent("P03a", "P03a", transform, True)
8987     Remember "0", feature
8988     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8991     doc.ClearSelection2 True
8992     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8993     Set feature = InsertComponent("P16a", "P16a", transform, False)
8994     Remember "1", feature
8995     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8998     doc.ClearSelection2 True
8999     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9001     doc.ClearSelection2 True
9002     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9003     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9004     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9005     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9007     doc.ClearSelection2 True
9008     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9009     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9010     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9011     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9017     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9018     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9020     doc.ClearSelection2 True
9021     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9022     Set feature = InsertComponent("P03a", "P03a", transform, True)
9023     Remember "0", feature
9024     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9027     doc.ClearSelection2 True
9028     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9029     Set feature = InsertComponent("P16a", "P16a", transform, False)
9030     Remember "1", feature
9031     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9032     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9034     doc.ClearSelection2 True
9035     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9037     doc.ClearSelection2 True
9038     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9039     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9040     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9041     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9043     doc.ClearSelection2 True
9044     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9045     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9046     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9047     Remember "2", feature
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
9059     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9062     doc.ClearSelection2 True
9063     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9064     Set feature = InsertComponent("P01a", "P01a", transform, True)
9065     Remember "0", feature
9066     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9069     doc.ClearSelection2 True
9070     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9071     Set feature = InsertComponent("P16a", "P16a", transform, False)
9072     Remember "1", feature
9073     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9076     doc.ClearSelection2 True
9077     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9078     tangentTry = 0
9079     tangentAlign = 1
9080     tangentLog = ""
9081     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9083         doc.ClearSelection2 True
9084         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9085         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9086         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9087         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9088         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9089         If tangentOk Then Exit Do
9090         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9091         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9093         doc.EditUndo2 1
9094         tangentAlign = 1 - tangentAlign
9095         tangentTry = tangentTry + 1
    Loop
9097     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9098     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9099     Remember "2", feature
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
9111     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9112     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9114     doc.ClearSelection2 True
9115     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9116     Set feature = InsertComponent("P01a", "P01a", transform, True)
9117     Remember "0", feature
9118     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9121     doc.ClearSelection2 True
9122     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9123     Set feature = InsertComponent("P16a", "P16a", transform, False)
9124     Remember "1", feature
9125     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9128     doc.ClearSelection2 True
9129     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9130     tangentTry = 0
9131     tangentAlign = 0
9132     tangentLog = ""
9133     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9135         doc.ClearSelection2 True
9136         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9137         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9138         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9139         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9140         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9141         If tangentOk Then Exit Do
9142         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9143         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9145         doc.EditUndo2 1
9146         tangentAlign = 1 - tangentAlign
9147         tangentTry = tangentTry + 1
    Loop
9149     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9150     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9151     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9160     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9163     doc.ClearSelection2 True
9164     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9165     Set feature = InsertComponent("P01a", "block", transform, True)
9166     Remember "0", feature
9167     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9170     doc.ClearSelection2 True
9171     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9172     Set feature = InsertComponent("P02a", "ring", transform, False)
9173     Remember "1", feature
9174     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9175     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9177     doc.ClearSelection2 True
9178     Set axis1 = WorldAxis(1, 0, 0)
9179     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9181     doc.ClearSelection2 True
9182     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9184     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9186     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9188     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9190     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9192     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9194     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9195     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9204     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9207     doc.ClearSelection2 True
9208     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9209     Set feature = InsertComponent("P01a", "block", transform, True)
9210     Remember "0", feature
9211     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9214     doc.ClearSelection2 True
9215     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9216     Set feature = InsertComponent("P02a", "ring", transform, False)
9217     Remember "1", feature
9218     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9221     doc.ClearSelection2 True
9222     Set axis1 = WorldAxis(1, 0, 0)
9223     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9225     doc.ClearSelection2 True
9226     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9228     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9230     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9232     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9234     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9236     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9238     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9239     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
9245     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9246     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9248     doc.ClearSelection2 True
9249     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9250     Set feature = InsertComponent("P01a", "block", transform, True)
9251     Remember "0", feature
9252     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9255     doc.ClearSelection2 True
9256     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9257     Set feature = InsertComponent("P02a", "ring", transform, False)
9258     Remember "1", feature
9259     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9260     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9262     doc.ClearSelection2 True
9263     AddConfigurationState "second", Array("ring"), "master"
9264     Set feature = lastFeature
9265     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9271     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9274     doc.ClearSelection2 True
9275     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9276     Set feature = InsertComponent("P01a", "block", transform, True)
9277     Remember "0", feature
9278     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9281     doc.ClearSelection2 True
9282     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9283     Set feature = InsertComponent("P02a", "ring", transform, False)
9284     Remember "1", feature
9285     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9286     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9288     doc.ClearSelection2 True
9289     AddConfigurationState "second", Array("ring"), "second"
9290     Set feature = lastFeature
9291     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
9297     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9300     doc.ClearSelection2 True
9301     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9302     Set feature = InsertComponent("P01a", "block", transform, True)
9303     Remember "0", feature
9304     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9307     doc.ClearSelection2 True
9308     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9309     Set feature = InsertComponent("P02a", "ring", transform, False)
9310     Remember "1", feature
9311     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9314     doc.ClearSelection2 True
9315     AddDisplayStateState "View1", Array("ring"), "Default"
9316     Set feature = lastFeature
9317     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9323     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9326     doc.ClearSelection2 True
9327     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9328     Set feature = InsertComponent("P01a", "block", transform, True)
9329     Remember "0", feature
9330     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9333     doc.ClearSelection2 True
9334     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9335     Set feature = InsertComponent("P02a", "ring", transform, False)
9336     Remember "1", feature
9337     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9340     doc.ClearSelection2 True
9341     AddDisplayStateState "View1", Array("ring"), "View1"
9342     Set feature = lastFeature
9343     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9350     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9351     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9353     doc.ClearSelection2 True
9354     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9355     Set feature = InsertComponent("P01a", "block", transform, True)
9356     Remember "0", feature
9357     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9360     doc.ClearSelection2 True
9361     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9362     Set feature = InsertComponent("P02a", "ring", transform, False)
9363     Remember "1", feature
9364     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9365     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9367     doc.ClearSelection2 True
9368     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9370     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9372     doc.GraphicsRedraw2
9373     Set feature = lastFeature
9374     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9381     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9384     doc.ClearSelection2 True
9385     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9386     Set feature = InsertComponent("P01a", "block", transform, True)
9387     Remember "0", feature
9388     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9391     doc.ClearSelection2 True
9392     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9393     Set feature = InsertComponent("P02a", "ring", transform, False)
9394     Remember "1", feature
9395     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9398     doc.ClearSelection2 True
9399     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9401     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9403     doc.GraphicsRedraw2
9404     Set feature = lastFeature
9405     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9412     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9415     doc.ClearSelection2 True
9416     StartSketch "XZ", Nothing, 0.0#
9417     p = LocalPoint(0.0#, 0.0#, 0.0#)
9418     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9419     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9421     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9422     EndEntity
9423     Require segment, "Sketch entity creation failed"
9424     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9426     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9428     doc.SketchManager.InsertSketch True
9429     Set feature = NewestFeature()
9430     Remember "axis_circle", feature
9431     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9432     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9434     doc.ClearSelection2 True
9435     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9436     Remember "curve", feature
9437     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9440     doc.ClearSelection2 True
9441     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9442     Remember "profile_plane", feature
9443     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9444     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9446     doc.ClearSelection2 True
9447     StartSketchOnFeature Ref("profile_plane")
9448     p = LocalPoint(0.01#, 0.0#, 0.0#)
9449     ProfileCentre p
9450     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9451     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9453     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9454     EndEntity
9455     Require segment, "Sketch entity creation failed"
9456     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9457     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9459     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9461     doc.SketchManager.InsertSketch True
9462     Set feature = NewestFeature()
9463     Remember "profile", feature
9464     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9465     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9467     doc.ClearSelection2 True
9468     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9470     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9471     Set feature = Ref("curve")
9472     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9474     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9475     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9482     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9483     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9485     doc.ClearSelection2 True
9486     StartSketch "XZ", Nothing, 0.0#
9487     p = LocalPoint(0.0#, 0.0#, 0.0#)
9488     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9489     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9491     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9492     EndEntity
9493     Require segment, "Sketch entity creation failed"
9494     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9496     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9498     doc.SketchManager.InsertSketch True
9499     Set feature = NewestFeature()
9500     Remember "axis_circle", feature
9501     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9504     doc.ClearSelection2 True
9505     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9506     Remember "curve", feature
9507     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9508     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9510     doc.ClearSelection2 True
9511     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9512     Remember "profile_plane", feature
9513     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9516     doc.ClearSelection2 True
9517     StartSketchOnFeature Ref("profile_plane")
9518     p = LocalPoint(0.01#, 0.0#, 0.0#)
9519     ProfileCentre p
9520     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9521     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9523     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9524     EndEntity
9525     Require segment, "Sketch entity creation failed"
9526     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9527     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9529     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9531     doc.SketchManager.InsertSketch True
9532     Set feature = NewestFeature()
9533     Remember "profile", feature
9534     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9537     doc.ClearSelection2 True
9538     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9540     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9541     Set feature = Ref("curve")
9542     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9544     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9545     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9552     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9555     doc.ClearSelection2 True
9556     StartSketch "XZ", Nothing, 0.0#
9557     p = LocalPoint(0.0#, 0.0#, 0.0#)
9558     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9559     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9561     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9562     EndEntity
9563     Require segment, "Sketch entity creation failed"
9564     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9566     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9568     doc.SketchManager.InsertSketch True
9569     Set feature = NewestFeature()
9570     Remember "axis_circle", feature
9571     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9574     doc.ClearSelection2 True
9575     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9576     Remember "curve", feature
9577     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9580     doc.ClearSelection2 True
9581     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9582     Remember "profile_plane", feature
9583     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9586     doc.ClearSelection2 True
9587     StartSketchOnFeature Ref("profile_plane")
9588     p = LocalPoint(0.01#, 0.0#, 0.0#)
9589     ProfileCentre p
9590     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9591     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9593     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9594     EndEntity
9595     Require segment, "Sketch entity creation failed"
9596     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9597     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9599     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9601     doc.SketchManager.InsertSketch True
9602     Set feature = NewestFeature()
9603     Remember "profile", feature
9604     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9607     doc.ClearSelection2 True
9608     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9610     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9611     Set feature = Ref("curve")
9612     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9614     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9615     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9622     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9623     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9625     doc.ClearSelection2 True
9626     StartSketch "XZ", Nothing, 0.0#
9627     p = LocalPoint(0.0#, 0.0#, 0.0#)
9628     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9629     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9631     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9632     EndEntity
9633     Require segment, "Sketch entity creation failed"
9634     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9636     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9638     doc.SketchManager.InsertSketch True
9639     Set feature = NewestFeature()
9640     Remember "axis_circle", feature
9641     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9644     doc.ClearSelection2 True
9645     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9646     Remember "curve", feature
9647     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9650     doc.ClearSelection2 True
9651     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9652     Remember "profile_plane", feature
9653     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9656     doc.ClearSelection2 True
9657     StartSketchOnFeature Ref("profile_plane")
9658     p = LocalPoint(0.01#, 0.0#, 0.0#)
9659     ProfileCentre p
9660     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9661     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9663     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9664     EndEntity
9665     Require segment, "Sketch entity creation failed"
9666     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9667     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9669     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9671     doc.SketchManager.InsertSketch True
9672     Set feature = NewestFeature()
9673     Remember "profile", feature
9674     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9677     doc.ClearSelection2 True
9678     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9680     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9681     Set feature = Ref("curve")
9682     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9684     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9685     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9692     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9695     doc.ClearSelection2 True
9696     StartSketch "XZ", Nothing, 0.0#
9697     p = LocalPoint(0.0#, 0.0#, 0.0#)
9698     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9699     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9701     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9702     EndEntity
9703     Require segment, "Sketch entity creation failed"
9704     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9706     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9708     doc.SketchManager.InsertSketch True
9709     Set feature = NewestFeature()
9710     Remember "axis_circle", feature
9711     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9714     doc.ClearSelection2 True
9715     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9716     Remember "curve", feature
9717     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9720     doc.ClearSelection2 True
9721     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9722     Remember "profile_plane", feature
9723     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9726     doc.ClearSelection2 True
9727     StartSketchOnFeature Ref("profile_plane")
9728     p = LocalPoint(0.01#, 0.0#, 0.0#)
9729     ProfileCentre p
9730     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9731     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9733     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9734     EndEntity
9735     Require segment, "Sketch entity creation failed"
9736     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9737     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9739     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9741     doc.SketchManager.InsertSketch True
9742     Set feature = NewestFeature()
9743     Remember "profile", feature
9744     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9747     doc.ClearSelection2 True
9748     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9750     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9751     Set feature = Ref("curve")
9752     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9754     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9755     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9762     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9765     doc.ClearSelection2 True
9766     StartSketch "XZ", Nothing, 0.0#
9767     p = LocalPoint(0.0#, 0.0#, 0.0#)
9768     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9769     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9771     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9772     EndEntity
9773     Require segment, "Sketch entity creation failed"
9774     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9776     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9778     doc.SketchManager.InsertSketch True
9779     Set feature = NewestFeature()
9780     Remember "axis_circle", feature
9781     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9782     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9784     doc.ClearSelection2 True
9785     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9786     Remember "curve", feature
9787     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9790     doc.ClearSelection2 True
9791     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9792     Remember "profile_plane", feature
9793     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9796     doc.ClearSelection2 True
9797     StartSketchOnFeature Ref("profile_plane")
9798     p = LocalPoint(0.01#, 0.0#, 0.0#)
9799     ProfileCentre p
9800     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9801     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9803     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9804     EndEntity
9805     Require segment, "Sketch entity creation failed"
9806     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9807     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9809     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9811     doc.SketchManager.InsertSketch True
9812     Set feature = NewestFeature()
9813     Remember "profile", feature
9814     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9817     doc.ClearSelection2 True
9818     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9820     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9821     Set feature = Ref("curve")
9822     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9824     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9825     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9832     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9835     doc.ClearSelection2 True
9836     StartSketch "XZ", Nothing, 0.0#
9837     p = LocalPoint(0.0#, 0.0#, 0.0#)
9838     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9839     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9841     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9842     EndEntity
9843     Require segment, "Sketch entity creation failed"
9844     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9846     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9848     doc.SketchManager.InsertSketch True
9849     Set feature = NewestFeature()
9850     Remember "axis_circle", feature
9851     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
9852     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9854     doc.ClearSelection2 True
9855     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9856     Remember "curve", feature
9857     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9860     doc.ClearSelection2 True
9861     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9862     Remember "profile_plane", feature
9863     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9866     doc.ClearSelection2 True
9867     StartSketchOnFeature Ref("profile_plane")
9868     p = LocalPoint(0.01#, 0.0#, 0.0#)
9869     ProfileCentre p
9870     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9871     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9873     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9874     EndEntity
9875     Require segment, "Sketch entity creation failed"
9876     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9877     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9879     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9881     doc.SketchManager.InsertSketch True
9882     Set feature = NewestFeature()
9883     Remember "profile", feature
9884     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9887     doc.ClearSelection2 True
9888     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9890     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9891     Set feature = Ref("curve")
9892     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9894     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9895     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9902     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9905     doc.ClearSelection2 True
9906     StartSketch "XZ", Nothing, 0.0#
9907     p = LocalPoint(0.0#, 0.0#, 0.0#)
9908     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9909     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9911     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9912     EndEntity
9913     Require segment, "Sketch entity creation failed"
9914     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9916     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9918     doc.SketchManager.InsertSketch True
9919     Set feature = NewestFeature()
9920     Remember "axis_circle", feature
9921     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9924     doc.ClearSelection2 True
9925     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
9926     Remember "curve", feature
9927     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9930     doc.ClearSelection2 True
9931     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9932     Remember "profile_plane", feature
9933     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9936     doc.ClearSelection2 True
9937     StartSketchOnFeature Ref("profile_plane")
9938     p = LocalPoint(0.01#, 0.0#, 0.0#)
9939     ProfileCentre p
9940     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9941     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9943     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9944     EndEntity
9945     Require segment, "Sketch entity creation failed"
9946     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9947     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9949     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9951     doc.SketchManager.InsertSketch True
9952     Set feature = NewestFeature()
9953     Remember "profile", feature
9954     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9957     doc.ClearSelection2 True
9958     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9960     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9961     Set feature = Ref("curve")
9962     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9964     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9965     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9974     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9977     doc.ClearSelection2 True
9978     StartSketch "XZ", Nothing, 0.0#
9979     p = LocalPoint(0.0#, 0.0#, 0.0#)
9980     q = LocalPoint(0.04#, 0.0#, 0.0#)
9981     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9982     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9984     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9985     EndEntity
9986     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9988     segment.ConstructionGeometry = False
9989     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9990     p = LocalPoint(0.04#, 0.0#, 0.0#)
9991     q = LocalPoint(0.04#, 0.0#, 0.005#)
9992     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9993     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9995     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9996     EndEntity
9997     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9999     segment.ConstructionGeometry = False
10000     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10001     p = LocalPoint(0.04#, 0.0#, 0.005#)
10002     q = LocalPoint(0.005#, 0.0#, 0.005#)
10003     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10004     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10006     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10007     EndEntity
10008     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10010     segment.ConstructionGeometry = False
10011     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10012     p = LocalPoint(0.005#, 0.0#, 0.005#)
10013     q = LocalPoint(0.005#, 0.0#, 0.03#)
10014     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10015     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10017     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10018     EndEntity
10019     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10021     segment.ConstructionGeometry = False
10022     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10023     p = LocalPoint(0.005#, 0.0#, 0.03#)
10024     q = LocalPoint(0.0#, 0.0#, 0.03#)
10025     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10026     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10028     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10029     EndEntity
10030     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10032     segment.ConstructionGeometry = False
10033     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10034     p = LocalPoint(0.0#, 0.0#, 0.03#)
10035     q = LocalPoint(0.0#, 0.0#, 0.0#)
10036     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10037     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10039     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10040     EndEntity
10041     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10043     segment.ConstructionGeometry = False
10044     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10046     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10048     doc.SketchManager.InsertSketch True
10049     Set feature = NewestFeature()
10050     Remember "0", feature
10051     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10054     doc.ClearSelection2 True
10055     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10057     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10059     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10060     Remember "1", feature
10061     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10064     doc.ClearSelection2 True
10065     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10066     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10068     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10069     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10074     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10077     doc.ClearSelection2 True
10078     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10079     Set feature = doc
10080     Remember "0", feature
End Sub
