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

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2088     bodies = SolidBodies()
2089     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2091         properties = body.GetMassProperties(1#)
2092         total = total + CDbl(properties(LBound(properties) + 3))
2093         For i = 0 To 2
2094             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2097     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2098     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2105     direction(axisIndex) = side
2106     bodies = SolidBodies()
2107     first = True
2108     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2110         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2111         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2116         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2117         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2123     measured = MeasuredVolume()
2124     tolerance = 0.0001 * Abs(expected)
2125     If tolerance < 0.05 Then tolerance = 0.05
2126     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2127     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2132     measured = MeasuredExtreme(axisIndex, side)
2133     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2134     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2135     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2140     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2141     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2142     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2147     Set feature = FindFeature("SheetMetal")
2148     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2150     Set sheetData = feature.GetDefinition()
2151     Require sheetData, "Sheet-Metal feature data unavailable"
2152     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2157             Set allowance = sheetData.GetCustomBendAllowance()
2158             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2160             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2162             measured = allowance.KFactor
    End Select
2164     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2165     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2169     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2170     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2176     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2178         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2179         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2181         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2183         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2186     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2188     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2189     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2199     baseRoute = ""
2200     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2201     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2202     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2204     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2205     If Not feature Is Nothing Then
2206         baseRoute = "insert"
2207         Set BaseFlangeFeature = feature
2208         Exit Function
    End If
2210     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2214     RecordMitigation "baseflange-doc-example", True, True
2215     PrepareBaseFlange profileFeature, kFactor, False
2216     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2218     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2219     If Not feature Is Nothing Then
2220         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2222         Set sheet = FindFeature("SheetMetal")
2223         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2225         Set sheetData = sheet.GetDefinition()
2226         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2228         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2230         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2232         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2234         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2236         sheetData.ReleaseSelectionAccess
2237         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2238         baseRoute = "insert"
2239         Set BaseFlangeFeature = feature
2240         Exit Function
    End If
2242     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2244     RecordMitigation "baseflange-featuredata", True, True
2245     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2246     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2248     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2249     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2251     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2253     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2256     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2258         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2260         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2263         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2266     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2268     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2270     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2272     Set feature = doc.FeatureManager.CreateFeature(baseData)
2273     If Not feature Is Nothing Then
2274         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2275         baseRoute = "featuredata"
2276         Set BaseFlangeFeature = feature
2277         Exit Function
    End If
2279     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2280     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2286     Set flange = FindFeature("SMBaseFlange")
2287     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2289     Set baseFlangeData = flange.GetDefinition()
2290     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2292     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2293     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2295         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2297         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2300         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2302         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2305     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2307     baseFlangeData.ReleaseSelectionAccess
2308     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2309     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2314     near = MeasuredExtreme(axisIndex, -side)
2315     far = MeasuredExtreme(axisIndex, side)
2316     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2317         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2319         BaseFlangeSide = "wrong"
    Else
2321         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2326     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2331     doc.EditUndo2 1
2332     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2341     Set profileFeature = lastFeature
2342     Require profileFeature, "Base flange profileFeature sketch missing"
2343     origin = planeOffset * 1000#
2344     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2346     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2347     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2348     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2349     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2351         RecordMitigation "baseflange-thicken-reverse", True, True
2352         BaseFlangeUndo
2353         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2354         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2355         If verdict = "ok" Then
2356             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2358             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2361             RecordMitigation "baseflange-reverse-direction", True, True
2362             BaseFlangeUndo
2363             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2364             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2365             If verdict = "ok" Then
2366                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2368                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2371                 RecordMitigation "baseflange-modify-reverse", True, True
2372                 BaseFlangeUndo
2373                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2374                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2375                 For Each member In Array("ReverseThickness", "ReverseDirection")
2376                     If verdict = "ok" Then Exit For
2377                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2378                     FlipBuiltBaseFlange CStr(member), tried
2379                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2380                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2381                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2382                         FlipBuiltBaseFlange CStr(member), tried
2383                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2386                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2387                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2391     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2392     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2401     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2403     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2404     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2406     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2408     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2410     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2412     Set profileSketch = doc.SketchManager.ActiveSketch
2413     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2415     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2416     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2417     If IsArray(spanStart) Then
2418         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2419         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2420         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2424         doc.ClearSelection2 True
2425         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2427         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2429         segments = profileSketch.GetSketchSegments()
2430         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2431         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2433         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2435         Set endPoint = profileLine.GetEndPoint2()
2436         Require startPoint, "Converted flange edge has no start point"
2437         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2439         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2441         pb = Array(endPoint.X, endPoint.Y, 0#)
2442         count = 4
    End If
2444     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2445     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2446     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2447     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2448     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2449     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2450     For i = 0 To count - 2
2451         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2452         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2454         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2455         EndEntity
2456         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2459     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2461     doc.SketchManager.InsertSketch True
2462     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2466     Set flangeEdges(0) = edge
2467     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2468     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2476     ReDim edges(count - 1)
2477     ReDim sketches(count - 1)
2478     For i = 0 To count - 1
2479         Set edges(i) = flangeEdges(i)
2480         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2483     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2484     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2485     edgeList = edges
2486     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2488     result = flangeData.AddEdges(edgeList, sketchList)
2489     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2491     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2493     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2495     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2497     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2499     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2501     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2503     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2505     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2507     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2509     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2510     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2512         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2514         flangeData.UseReliefRatio = (reliefMode = 1)
2515         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2517             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2520             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2522             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2526     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2527     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2529     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2530     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2532     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2533     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2534         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2536     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
2540     If reliefType = swCornerTearRelief Then Exit Sub
    stepLabel = currentIdentity & ": SlotLength"
2542     If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Object, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long, readback As String
2552     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2554     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2556     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2557     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2559     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2561     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2562     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2566         RecordMitigation "corner-relief-body-scope", True, True
2567         bodyList = SolidBodies()
2568         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2569         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2571         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2573         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2574         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2575         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2576         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2578         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2579         If reliefError = swCornerReliefError_InvalidBody Then
2580             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2582             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2583             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2585             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2587         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2589     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2590     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2591     For index = LBound(corners) To UBound(corners)
2592         Set cornerItem = corners(index)
2593         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2595             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
2597             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
2599             cornerItem.SlotWidth = sizeValue
        End If
    Next index
    ' Round 9 probe candidates for the read-back (field, 34.4.0: GetCornerAtIndex with a Variant holder died with Err 13, type mismatch):
    ' the holder declared As Object, the size read from the corner objects CollectAllCorners returned, or no read-back at all.
2604     readback = probeCandidate
2605     If Len(readback) = 0 Then readback = "getcorner-as-object"
2606     callInputs = callInputs & " readback=" & readback
2607     If readback = "getcorner-as-object" Then
2608         For index = 0 To UBound(corners) - LBound(corners)
2609             Set holder = Nothing
    stepLabel = currentIdentity & ": GetCornerAtIndex"
2611             reliefError = cornerData.GetCornerAtIndex(index, holder)
2612             If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2613             Set cornerItem = holder
2614             CheckCornerSize cornerItem, index, reliefType, sizeValue
        Next index
    ElseIf readback = "collected-corners-readback" Then
2617         For index = LBound(corners) To UBound(corners)
2618             Set cornerItem = corners(index)
2619             CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
        Next index
    End If
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2623     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2624     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2625     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2635     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2637     b = edge.GetEndVertex().GetPoint()
2638     length = PointDistance(a, b)
2639     If kind = "width" Then
2640         If PointDistance(corner, b) < 0.000000001 Then
2641             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2643             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2645         startAt = firstValue: endAt = firstValue + secondValue
    Else
2647         k = 0
2648         For i = 1 To 2
2649             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2651         If b(k) < a(k) Then
2652             swap = a: a = b: b = swap
        End If
2654         startAt = firstValue: endAt = length - secondValue
    End If
2656     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2657     For i = 0 To 2
2658         unit(i) = (b(i) - a(i)) / length
2659         startPoint(i) = a(i) + unit(i) * startAt
2660         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2662     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2669     first = LBound(matrix)
2670     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2671     length = Sqr(du * du + dv * dv)
2672     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2673     nu = -dv / length: nv = du / length
2674     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2675     If component * side < 0 Then
2676         nu = -nu: nv = -nv: component = -component
    End If
2678     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2679     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2690     candidate = probeCandidate
2691     If Len(candidate) = 0 Then candidate = "reverse-false"
2692     reverseSide = (Right$(candidate, 12) = "reverse-true")
2693     before = MeasuredExtreme(hemAxis, 1)
2694     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2695     target(0) = x: target(1) = y: target(2) = z
2696     If Left$(candidate, 15) = "edge-other-face" Then
2697         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2700     doc.ClearSelection2 True
2701     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2702     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2704     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2705     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2707     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2708     after = MeasuredExtreme(hemAxis, 1)
2709     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2710     added = volumeAfter - volumeBefore
2711     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2712     If added < 0.001 Then
2713         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2714         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2716     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2717     middle = before - thickness * 1000# / 2#
2718     delta = centroid - middle
2719     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2720     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2721     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2722     probeNote = noteText
2723     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2728     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2729     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2730         RecordMitigation "hem-edge-at-flange-top", False, True
2731         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2736     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2746     matrix = view.ModelToViewTransform.ArrayData
2747     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2748     first = LBound(matrix)
2749     For i = 0 To 5
2750         ones = 0
2751         zeros = 0
2752         For j = 0 To 2
2753             If i < 3 Then
2754                 value = CDbl(matrix(first + 3 * i + j))
            Else
2756                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2758             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2759             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2761         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2763     For i = 0 To 2
2764         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2771     first = LBound(matrix)
2772     For j = 0 To 2
2773         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2775     For i = 0 To 2
2776         For j = 0 To 2
2777             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2780     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2784     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2792     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2797     For i = 0 To 2
2798         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2800     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2806     stored = record(key)
2807     If convert = 0 Then
2808         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2810         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2821     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2823     matrix = view.ModelToViewTransform.ArrayData
2824     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2826     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2827     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2828     Set found = New Collection
2829     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2831         Set curve = entity.GetCurve()
2832         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2834             If curve.IsLine() Then
2835                 Set record = CreateObject("Scripting.Dictionary")
2836                 record("kind") = "line"
2837                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2839                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2841                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2843                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2846                 parameters = curve.CircleParams
2847                 Set record = CreateObject("Scripting.Dictionary")
2848                 record("kind") = "circle"
2849                 Set record("entity") = entity
2850                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2852                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2857     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2858     chosen = -1
2859     For convert = 0 To 1
2860         ok = True
2861         For Each record In found
2862             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2863             If record("kind") = "line" Then
2864                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2867         If ok Then
2868             chosen = convert
2869             Exit For
        End If
    Next convert
2872     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2873     spaceName = IIf(chosen = 0, "model", "view")
2874     For Each record In found
2875         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2876         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2878     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2884     For Each record In records
2885         If record("kind") = "line" Then
2886             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2887                 Set PlanSingle = record
2888                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2897     For Each record In records
2898         If record("kind") = "circle" Then
2899             If NearFlat(record("a"), point) Then
2900                 Set PlanReference = record
2901                 Exit Function
            End If
        End If
    Next record
2905     For Each record In records
2906         If record("kind") = "line" Then
2907             a = record("a")
2908             b = record("b")
2909             runX = b(0) - a(0)
2910             runY = b(1) - a(1)
2911             size = Sqr(runX * runX + runY * runY)
2912             If size > 0.000000001 Then
2913                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2914                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2915                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2916                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2917                         Set PlanReference = record
2918                         Exit Function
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
2930     dx = second(0) - first(0)
2931     dy = second(1) - first(1)
2932     length = Sqr(dx * dx + dy * dy)
2933     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2934     Set lineRecord = PlanSingle(records, first, second)
2935     If Not lineRecord Is Nothing Then
2936         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2938         DimensionPlan.Add lineRecord
2939         Exit Function
    End If
2941     Set one = PlanReference(records, first, dx / length, dy / length)
2942     Set two = PlanReference(records, second, dx / length, dy / length)
2943     If one Is Nothing Or two Is Nothing Then Exit Function
2944     If one Is two Then Exit Function
2945     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2947     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2949     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2953     On Error GoTo Failed
2954     Pick entity, appendSelection, 0
2955     TryPick = True
2956     Exit Function
Failed:
2958     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2965     doc.ClearSelection2 True
2966     If source Is Nothing Then
2967         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2969         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2972         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2974         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2976         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2978     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2980     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2982     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2983         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2985         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2987         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2989         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2990         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2992     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2998     For Each record In plan
2999         If Len(kinds) > 0 Then kinds = kinds & "+"
3000         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3003     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3005     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3007     doc.ClearSelection2 True
3008     Set pickView = view
3009     i = 0
3010     For Each record In plan
3011         If Not TryPick(record("entity"), i > 0) Then
3012             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3014             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3015             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3017         i = i + 1
    Next record
3019     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3021     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3023     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3025     Set display = doc.AddDimension2(textX, textY, 0#)
3026     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3028     Set dimensionValue = display.GetDimension2(0)
3029     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3031     measured = dimensionValue.SystemValue / 0.001
3032     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3034     doc.ClearSelection2 True
3035     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3041     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3043     Set view = drawingInterface.GetFirstView()
3044     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3046         Set display = view.GetFirstDisplayDimension5()
3047         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3049             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3050             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3052             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3054             If seen.Exists(key) Then
3055                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3058                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3061             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3064         Set view = view.GetNextView()
    Loop
3066     For i = LBound(expected) To UBound(expected)
3067         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3069         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3070         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3072             seen.Remove key
        Else
3074             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3078     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3079     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3090     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3092     Set sheetObject = drawingInterface.GetCurrentSheet()
3093     Require sheetObject, "The new drawing has no current sheet"
3094     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3096     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3097     labels = Array("base", "vertical", "beside")
3098     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3099     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3100     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3101     For k = 0 To 2
3102         Set activeView = views(k)
3103         axes(k) = ViewDrop(activeView)
3104         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3106         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3108     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3109     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3110     ReDim expected(UBound(dims))
3111     For index = 0 To UBound(dims)
3112         dimensionItem = dims(index)
3113         expected(index) = CDbl(dimensionItem(0))
3114         chosenView = -1
3115         For k = 0 To 2
3116             If Not cacheDone(k) Then
3117                 Set activeView = views(k)
3118                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3119                 cacheDone(k) = True
            End If
3121             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3122             If Not plan Is Nothing Then
3123                 chosenView = k
3124                 Exit For
            End If
        Next k
3127         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3128         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3130         outline = activeView.GetOutline()
3131         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3132         text = ""
    stepLabel = currentIdentity & ": Count"
3134         For k = 0 To plan.Count - 1
3135             If k > 0 Then text = text & " + "
3136             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3139         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3141     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3148     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3150     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3151     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3153     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3154     If Err.Number = 0 Then SaveFile path
3155     failureNumber = Err.Number
3156     failure = Err.Description
3157     failingStep = stepLabel
3158     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3160     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3161     stepLabel = failingStep
3162     On Error GoTo 0
3163     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3164     stepLabel = currentIdentity & ": DXF file check"
3165     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3167     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3169     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3171     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3176     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3177     Set BreakCornerFeature = NewestFeature()
3178     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3180     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3186     Set FoldedFlatPattern = FindFeature("FlatPattern")
3187     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3189     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3190     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3191     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3203     along = distance: across = distance * Tan(angle)
3204     If wantFlipped Then
3205         wanted = across: other = along
    Else
3207         wanted = along: other = across
    End If
3209     flipBit = wantFlipped
3210     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3212         doc.ClearSelection2 True
3213         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3214         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3216         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3217         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3218         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3220         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3221         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3222         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3223         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3224         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3226         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3228         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3230         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3231         flipBit = Not flipBit
    Next attempt
3233     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3234     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3241     RecordMitigation "fillet3-variable-doc-example", True, True
3242     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3244     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3246         doc.ClearSelection2 True
3247         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3250     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3251     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3262     RecordMitigation "fillet-variable-featuredata", True, True
3263     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3264     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3265     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3267     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3269     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3270     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3272     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3273     Set edgeArray(0) = edge
3274     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3276     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3278     count = filletData.FilletItemsCount
3279     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3281         RecordMitigation "fillet-variable-access-selections", True, True
3282         firstCount = count
3283         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3284         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3286         accessed = filletData.AccessSelections(doc, Nothing)
3287         failureNumber = Err.Number
3288         failure = Err.Description
3289         Err.Clear
3290         On Error GoTo 0
3291         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3295             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3296             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3298         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3300         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3302         count = filletData.FilletItemsCount
3303         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3305             If accessed Then filletData.ReleaseSelectionAccess
3306             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3308         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3311     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3313     Set ends(1) = edge.GetEndVertex()
3314     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3316         Set filletItem = filletData.GetFilletItemAtIndex(index)
3317         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3318         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3320         point = filletItem.GetPoint()
3321         failure = Err.Description
3322         If Err.Number <> 0 Then point = Empty
3323         Err.Clear
3324         On Error GoTo 0
3325         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3326         matched = -1
3327         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3329             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3331         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3332         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3333         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3335         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3338     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3340     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3341     If VariableFilletFeatureData Is Nothing Then
3342         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3344         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
3349     If value Then
3350         YesNo = "True"
    Else
3352         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3361     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3363     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3365     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3366     If selected Or after = before + 1 Then
3367         If Not selected Then
3368             RecordMitigation "feature-select2-false-but-selected", True, True
3369             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3371         Exit Sub
    End If
3373     If Len(byNameType) > 0 Then
3374         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3376         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3378         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3379             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3380             Exit Sub
        End If
    End If
3383     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Sub SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3389     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3390     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3392         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3394         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3396         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3397         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3398         If grew = 1 Then
3399             If i > 0 Then
3400                 RecordMitigation "start-point-select-type", True, True
3401                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3403             Exit Sub
        End If
    Next i
3406     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Sub

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3412     If candidate Is Nothing Then
3413         Set made = NewestFeature()
    Else
3415         Set made = candidate
    End If
3417     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3419     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3421     shown = made.Name
3422     For Each piece In Split(LCase$(wanted), "|")
3423         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3425     If shown = beforeName Or Not found Then
3426         stepLabel = currentIdentity & ": " & apiName
3427         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3429     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3434     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3436     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3440     If returned Then Exit Sub
3441     RecordMitigation "variable-helix-call-returned-false", False, True
3442     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3450     Set helixData = helix.GetDefinition()
3451     If helixData Is Nothing Then
3452         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3453         Exit Sub
    End If
3455     pitchCount = "n/a"
3456     If wantVariable Then
3457         pitchCount = "unreadable"
3458         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3460         pitchCount = CStr(helixData.PitchCount)
3461         If Err.Number <> 0 Then pitchCount = "unreadable"
3462         Err.Clear
3463         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3466     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3468     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3473     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3474     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3476         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3478     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3480         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3482     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3484         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3486     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3487     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3494     doc.ClearSelection2 True
3495     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3496     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3498     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3499     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3500     HelixReadBack made, expected, label, False
3501     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Defined by pitch and revolution; every later
    ' region's Height argument carries its cumulative revolutions.
    Dim beforeName As String, candidate As Object, made As Object, i As Long
    stepLabel = currentIdentity & ": ClearSelection2"
3509     doc.ClearSelection2 True
3510     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3511     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3513     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, swHelixDefinedBy_PitchAndRevolution, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3515     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3516     For i = 1 To (UBound(regions) + 1) \ 3 - 1
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3518         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(regions(3 * i), regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3521     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3522     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3523     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3524     Set BuildVariableHelix = made
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve (mark 0) and coincident with its start point (mark 1).
    Dim beforeName As String, made As Object, summary As String
    stepLabel = currentIdentity & ": ClearSelection2"
3531     doc.ClearSelection2 True
3532     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3533     SelectStartPoint x, y, z
3534     summary = SelectionSummary()
3535     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3537     Set made = doc.FeatureManager.InsertRefPlane(swRefPlaneReferenceConstraint_Perpendicular, 0#, swRefPlaneReferenceConstraint_Coincident, 0#, 0, 0#)
3538     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3539     Set PlaneNormalToCurve = made
End Function

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3545     doc.ClearSelection2 True
3546     sketchPlane = "on_plane"
3547     Require planeFeature, "Profile plane was not built"
3548     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3550     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3552     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3557     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3558     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3559     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3566     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3568     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3570     Set centrePoint = circleSegment.GetCenterPoint2()
3571     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3573     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3575     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3577     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3579     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3581     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3582     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3584     doc.SketchAddConstraints "sgATPIERCE"
3585     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3586     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3588     doc.ClearSelection2 True
3589     Exit Sub
Skipped:
3591     reason = Err.Description
3592     On Error Resume Next
3593     RecordMitigation "pierce-relation-skipped", True, True
3594     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3595     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3597     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3601     Select Case index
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
3713     Select Case index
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
3825     Select Case index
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
3837     Select Case index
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
3949     checkFailures = ""
3950     checkReport = ""
3951     Select Case index
        Case 0
3953             ExpectVolume 6000.0#
3954             ExpectBound 0, -1, -10.0#
3955             ExpectBound 1, -1, -15.0#
3956             ExpectBound 2, -1, 0.0#
3957             ExpectBound 0, 1, 10.0#
3958             ExpectBound 1, 1, 15.0#
3959             ExpectBound 2, 1, 10.0#
        Case 1
3961             ExpectVolume 7200.0#
3962             ExpectBound 0, -1, -10.0#
3963             ExpectBound 1, -1, -15.0#
3964             ExpectBound 2, -1, 0.0#
3965             ExpectBound 0, 1, 10.0#
3966             ExpectBound 1, 1, 15.0#
3967             ExpectBound 2, 1, 12.0#
        Case 2
3969             ExpectVolume 62831.85#
3970             ExpectBound 0, -1, -30.0#
3971             ExpectBound 1, -1, -30.0#
3972             ExpectBound 2, -1, 0.0#
3973             ExpectBound 0, 1, 30.0#
3974             ExpectBound 1, 1, 30.0#
3975             ExpectBound 2, 1, 40.0#
        Case 3
3977             ExpectVolume 47123.89#
3978             ExpectBound 2, -1, 0.0#
3979             ExpectBound 2, 1, 40.0#
        Case 4
3981             ExpectVolume 5803.65#
3982             ExpectBound 0, -1, -10.0#
3983             ExpectBound 1, -1, -15.0#
3984             ExpectBound 2, -1, 0.0#
3985             ExpectBound 0, 1, 10.0#
3986             ExpectBound 1, 1, 15.0#
3987             ExpectBound 2, 1, 10.0#
        Case 5
3989             ExpectVolume 5671.7#
3990             ExpectBound 0, -1, -10.0#
3991             ExpectBound 1, -1, -15.0#
3992             ExpectBound 2, -1, 0.0#
3993             ExpectBound 0, 1, 10.0#
3994             ExpectBound 1, 1, 15.0#
3995             ExpectBound 2, 1, 10.0#
        Case 6
3997             ExpectVolume 5991.42#
3998             ExpectBound 0, -1, -10.0#
3999             ExpectBound 1, -1, -15.0#
4000             ExpectBound 2, -1, 0.0#
4001             ExpectBound 0, 1, 10.0#
4002             ExpectBound 1, 1, 15.0#
4003             ExpectBound 2, 1, 10.0#
        Case 7
4005             ExpectVolume 5980.69#
4006             ExpectBound 0, -1, -10.0#
4007             ExpectBound 1, -1, -15.0#
4008             ExpectBound 2, -1, 0.0#
4009             ExpectBound 0, 1, 10.0#
4010             ExpectBound 1, 1, 15.0#
4011             ExpectBound 2, 1, 10.0#
        Case 8
4013             ExpectVolume 5982.83#
4014             ExpectBound 0, -1, -10.0#
4015             ExpectBound 1, -1, -15.0#
4016             ExpectBound 2, -1, 0.0#
4017             ExpectBound 0, 1, 10.0#
4018             ExpectBound 1, 1, 15.0#
4019             ExpectBound 2, 1, 10.0#
        Case 9
4021             ExpectBound 0, -1, -10.0#
4022             ExpectBound 1, -1, -15.0#
4023             ExpectBound 2, -1, 0.0#
4024             ExpectBound 0, 1, 10.0#
4025             ExpectBound 1, 1, 15.0#
4026             ExpectBound 2, 1, 10.0#
        Case 10
4028             ExpectBound 0, -1, -10.0#
4029             ExpectBound 1, -1, -15.0#
4030             ExpectBound 2, -1, 0.0#
4031             ExpectBound 0, 1, 10.0#
4032             ExpectBound 1, 1, 15.0#
4033             ExpectBound 2, 1, 10.0#
        Case 11
4035             ExpectVolume 5990.0#
4036             ExpectBound 0, -1, -10.0#
4037             ExpectBound 1, -1, -15.0#
4038             ExpectBound 2, -1, 0.0#
4039             ExpectBound 0, 1, 10.0#
4040             ExpectBound 1, 1, 15.0#
4041             ExpectBound 2, 1, 10.0#
        Case 12
4043             ExpectVolume 5977.5#
4044             ExpectBound 0, -1, -10.0#
4045             ExpectBound 1, -1, -15.0#
4046             ExpectBound 2, -1, 0.0#
4047             ExpectBound 0, 1, 10.0#
4048             ExpectBound 1, 1, 15.0#
4049             ExpectBound 2, 1, 10.0#
        Case 13
4051             ExpectVolume 5980.0#
4052             ExpectBound 0, -1, -10.0#
4053             ExpectBound 1, -1, -15.0#
4054             ExpectBound 2, -1, 0.0#
4055             ExpectBound 0, 1, 10.0#
4056             ExpectBound 1, 1, 15.0#
4057             ExpectBound 2, 1, 10.0#
        Case 14
4059             ExpectVolume 5980.0#
4060             ExpectBound 0, -1, -10.0#
4061             ExpectBound 1, -1, -15.0#
4062             ExpectBound 2, -1, 0.0#
4063             ExpectBound 0, 1, 10.0#
4064             ExpectBound 1, 1, 15.0#
4065             ExpectBound 2, 1, 10.0#
        Case 15
4067             ExpectVolume 5976.91#
4068             ExpectBound 0, -1, -10.0#
4069             ExpectBound 1, -1, -15.0#
4070             ExpectBound 2, -1, 0.0#
4071             ExpectBound 0, 1, 10.0#
4072             ExpectBound 1, 1, 15.0#
4073             ExpectBound 2, 1, 10.0#
        Case 16
4075             ExpectVolume 5976.91#
4076             ExpectBound 0, -1, -10.0#
4077             ExpectBound 1, -1, -15.0#
4078             ExpectBound 2, -1, 0.0#
4079             ExpectBound 0, 1, 10.0#
4080             ExpectBound 1, 1, 15.0#
4081             ExpectBound 2, 1, 10.0#
        Case 17
4083             ExpectVolume 2098.5#
4084             ExpectBound 0, -1, -10.0#
4085             ExpectBound 1, -1, -15.0#
4086             ExpectBound 2, -1, 0.0#
4087             ExpectBound 0, 1, 10.0#
4088             ExpectBound 1, 1, 15.0#
4089             ExpectBound 2, 1, 10.0#
        Case 18
4091             ExpectVolume 2672.0#
4092             ExpectBound 0, -1, -10.0#
4093             ExpectBound 1, -1, -15.0#
4094             ExpectBound 2, -1, 0.0#
4095             ExpectBound 0, 1, 10.0#
4096             ExpectBound 1, 1, 15.0#
4097             ExpectBound 2, 1, 10.0#
        Case 19
4099             ExpectVolume 11623.01#
4100             ExpectBound 0, -1, 0.0#
4101             ExpectBound 1, -1, 0.0#
4102             ExpectBound 2, -1, 0.0#
4103             ExpectBound 0, 1, 60.0#
4104             ExpectBound 1, 1, 40.0#
4105             ExpectBound 2, 1, 5.0#
        Case 20
4107             ExpectVolume 11497.35#
4108             ExpectBound 0, -1, 0.0#
4109             ExpectBound 1, -1, 0.0#
4110             ExpectBound 2, -1, 0.0#
4111             ExpectBound 0, 1, 60.0#
4112             ExpectBound 1, 1, 40.0#
4113             ExpectBound 2, 1, 5.0#
        Case 21
4115             ExpectVolume 13288.94#
4116             ExpectBound 0, -1, -30.0#
4117             ExpectBound 1, -1, -30.0#
4118             ExpectBound 2, -1, 0.0#
4119             ExpectBound 0, 1, 30.0#
4120             ExpectBound 1, 1, 30.0#
4121             ExpectBound 2, 1, 5.0#
        Case 22
4123             ExpectVolume 13006.19#
4124             ExpectBound 0, -1, -30.0#
4125             ExpectBound 1, -1, -30.0#
4126             ExpectBound 2, -1, 0.0#
4127             ExpectBound 0, 1, 30.0#
4128             ExpectBound 1, 1, 30.0#
4129             ExpectBound 2, 1, 5.0#
        Case 23
4131             ExpectVolume 6250.0#
4132             ExpectBound 0, -1, -10.0#
4133             ExpectBound 1, -1, -20.0#
4134             ExpectBound 2, -1, 0.0#
4135             ExpectBound 0, 1, 10.0#
4136             ExpectBound 1, 1, 20.0#
4137             ExpectBound 2, 1, 10.0#
        Case 24
4139             ExpectVolume 6300.0#
4140             ExpectBound 0, -1, -10.0#
4141             ExpectBound 1, -1, -20.0#
4142             ExpectBound 2, -1, 0.0#
4143             ExpectBound 0, 1, 10.0#
4144             ExpectBound 1, 1, 20.0#
4145             ExpectBound 2, 1, 10.0#
        Case 25
4147             ExpectVolume 825.71#
        Case 26
4149             ExpectVolume 1290.17#
        Case 27
4151             ExpectBound 0, -1, -10.0#
4152             ExpectBound 1, -1, -10.0#
4153             ExpectBound 2, -1, 0.0#
4154             ExpectBound 0, 1, 10.0#
4155             ExpectBound 1, 1, 10.0#
4156             ExpectBound 2, 1, 30.0#
        Case 28
4158             ExpectBound 0, -1, -10.0#
4159             ExpectBound 1, -1, -10.0#
4160             ExpectBound 2, -1, 0.0#
4161             ExpectBound 0, 1, 10.0#
4162             ExpectBound 1, 1, 10.0#
4163             ExpectBound 2, 1, 40.0#
        Case 29
4165             ExpectVolume 6000.0#
4166             ExpectSize 0, 20.0#
4167             ExpectSize 1, 30.0#
4168             ExpectSize 2, 10.0#
        Case 30
4170             ExpectVolume 9375.0#
4171             ExpectSize 0, 25.0#
4172             ExpectSize 1, 30.0#
4173             ExpectSize 2, 12.5#
        Case 31
4175             ExpectVolume 392.7#
4176             ExpectBound 0, -1, -5.0#
4177             ExpectBound 1, -1, -5.0#
4178             ExpectBound 2, -1, 15.0#
4179             ExpectBound 0, 1, 5.0#
4180             ExpectBound 1, 1, 5.0#
4181             ExpectBound 2, 1, 20.0#
        Case 32
4183             ExpectVolume 392.7#
4184             ExpectBound 0, -1, -5.0#
4185             ExpectBound 1, -1, -5.0#
4186             ExpectBound 2, -1, 20.0#
4187             ExpectBound 0, 1, 5.0#
4188             ExpectBound 1, 1, 5.0#
4189             ExpectBound 2, 1, 25.0#
        Case 33
4191             ExpectVolume 299.43#
        Case 34
4193             ExpectVolume 318.09#
        Case 35
4195             ExpectVolume 6000.0#
4196             ExpectBound 0, -1, -10.0#
4197             ExpectBound 1, -1, -15.0#
4198             ExpectBound 2, -1, 0.0#
4199             ExpectBound 0, 1, 10.0#
4200             ExpectBound 1, 1, 15.0#
4201             ExpectBound 2, 1, 10.0#
        Case 36
4203             ExpectVolume 6000.0#
4204             ExpectBound 0, -1, -10.0#
4205             ExpectBound 1, -1, -15.0#
4206             ExpectBound 2, -1, 0.0#
4207             ExpectBound 0, 1, 10.0#
4208             ExpectBound 1, 1, 15.0#
4209             ExpectBound 2, 1, 10.0#
        Case 37
4211             ExpectVolume 392.7#
4212             ExpectSize 0, 5.0#
4213             ExpectSize 1, 5.0#
4214             ExpectSize 2, 20.0#
        Case 38
4216             ExpectVolume 12000.0#
4217             ExpectBound 0, -1, 0.0#
4218             ExpectBound 1, -1, 0.0#
4219             ExpectBound 2, -1, 0.0#
4220             ExpectBound 0, 1, 100.0#
4221             ExpectBound 1, 1, 60.0#
4222             ExpectBound 2, 1, 2.0#
4223             ExpectSheet "bend_radius", 1.0#
4224             ExpectSheet "k_factor", 0.44#
4225             ExpectSheet "thickness", 2.0#
        Case 39
4227             ExpectVolume 15000.0#
4228             ExpectBound 0, -1, 0.0#
4229             ExpectBound 1, -1, 0.0#
4230             ExpectBound 2, -1, 0.0#
4231             ExpectBound 0, 1, 100.0#
4232             ExpectBound 1, 1, 60.0#
4233             ExpectBound 2, 1, 2.5#
4234             ExpectSheet "bend_radius", 1.0#
4235             ExpectSheet "k_factor", 0.44#
4236             ExpectSheet "thickness", 2.5#
        Case 40
4238             ExpectVolume 15428.32#
4239             ExpectBound 0, -1, 0.0#
4240             ExpectBound 1, -1, 0.0#
4241             ExpectBound 2, -1, 0.0#
4242             ExpectBound 0, 1, 100.0#
4243             ExpectBound 2, 1, 20.0#
4244             ExpectSheet "bend_radius", 1.0#
4245             ExpectSheet "k_factor", 0.44#
4246             ExpectSheet "thickness", 2.0#
        Case 41
4248             ExpectVolume 16428.32#
4249             ExpectBound 0, -1, 0.0#
4250             ExpectBound 1, -1, 0.0#
4251             ExpectBound 2, -1, 0.0#
4252             ExpectBound 0, 1, 100.0#
4253             ExpectBound 2, 1, 25.0#
4254             ExpectSheet "bend_radius", 1.0#
4255             ExpectSheet "k_factor", 0.44#
4256             ExpectSheet "thickness", 2.0#
        Case 42
4258             ExpectSheet "bend_radius", 1.0#
4259             ExpectSheet "k_factor", 0.44#
4260             ExpectSheet "thickness", 2.0#
        Case 43
4262             ExpectSheet "bend_radius", 1.0#
4263             ExpectSheet "k_factor", 0.44#
4264             ExpectSheet "thickness", 2.0#
        Case 44
4266             ExpectSheet "bend_radius", 1.0#
4267             ExpectSheet "k_factor", 0.44#
4268             ExpectSheet "thickness", 2.0#
        Case 45
4270             ExpectBound 0, -1, 0.0#
4271             ExpectBound 1, -1, 0.0#
4272             ExpectBound 2, -1, 0.0#
4273             ExpectBound 0, 1, 100.0#
4274             ExpectBound 2, 1, 20.0#
4275             ExpectSheet "bend_radius", 1.0#
4276             ExpectSheet "k_factor", 0.44#
4277             ExpectSheet "thickness", 2.0#
        Case 46
4279             ExpectBound 0, -1, 0.0#
4280             ExpectBound 1, -1, 0.0#
4281             ExpectBound 2, -1, 0.0#
4282             ExpectBound 0, 1, 100.0#
4283             ExpectBound 2, 1, 20.0#
4284             ExpectSheet "bend_radius", 1.0#
4285             ExpectSheet "k_factor", 0.44#
4286             ExpectSheet "thickness", 2.0#
        Case 47
4288             ExpectVolume 15428.32#
4289             ExpectBound 0, -1, 0.0#
4290             ExpectBound 1, -1, 0.0#
4291             ExpectBound 2, -1, 0.0#
4292             ExpectBound 0, 1, 100.0#
4293             ExpectBound 2, 1, 20.0#
4294             ExpectSheet "bend_radius", 1.0#
4295             ExpectSheet "k_factor", 0.44#
4296             ExpectSheet "thickness", 2.0#
        Case 49
4298             ExpectBound 0, -1, 0.0#
4299             ExpectBound 1, -1, 0.0#
4300             ExpectBound 2, -1, 0.0#
4301             ExpectBound 2, 1, 20.0#
4302             ExpectSheet "bend_radius", 1.0#
4303             ExpectSheet "k_factor", 0.44#
4304             ExpectSheet "thickness", 2.0#
        Case 50
4306             ExpectBound 0, -1, 0.0#
4307             ExpectBound 1, -1, 0.0#
4308             ExpectBound 2, -1, 0.0#
4309             ExpectBound 2, 1, 20.0#
4310             ExpectSheet "bend_radius", 1.0#
4311             ExpectSheet "k_factor", 0.44#
4312             ExpectSheet "thickness", 2.0#
        Case 51
4314             ExpectBound 0, -1, 0.0#
4315             ExpectBound 1, -1, 0.0#
4316             ExpectBound 2, -1, 0.0#
4317             ExpectBound 2, 1, 20.0#
4318             ExpectSheet "bend_radius", 1.0#
4319             ExpectSheet "k_factor", 0.44#
4320             ExpectSheet "thickness", 2.0#
        Case 52
4322             ExpectBound 0, -1, 0.0#
4323             ExpectBound 1, -1, 0.0#
4324             ExpectBound 2, -1, 0.0#
4325             ExpectBound 2, 1, 20.0#
4326             ExpectSheet "bend_radius", 1.0#
4327             ExpectSheet "k_factor", 0.44#
4328             ExpectSheet "thickness", 2.0#
        Case 53
4330             ExpectBound 0, -1, 0.0#
4331             ExpectBound 1, -1, 0.0#
4332             ExpectBound 2, -1, 0.0#
4333             ExpectBound 2, 1, 20.0#
4334             ExpectSheet "bend_radius", 1.0#
4335             ExpectSheet "k_factor", 0.44#
4336             ExpectSheet "thickness", 2.0#
        Case 54
4338             ExpectBound 0, -1, 0.0#
4339             ExpectBound 1, -1, 0.0#
4340             ExpectBound 2, -1, 0.0#
4341             ExpectBound 2, 1, 20.0#
4342             ExpectSheet "bend_radius", 1.0#
4343             ExpectSheet "k_factor", 0.44#
4344             ExpectSheet "thickness", 2.0#
        Case 55
4346             ExpectVolume 16970.8#
4347             ExpectSheet "bend_radius", 1.0#
4348             ExpectSheet "k_factor", 0.44#
4349             ExpectSheet "thickness", 2.0#
        Case 56
4351             ExpectVolume 17027.88#
4352             ExpectSheet "bend_radius", 1.0#
4353             ExpectSheet "k_factor", 0.44#
4354             ExpectSheet "thickness", 2.0#
        Case 60
4356             ExpectVolume 16970.8#
4357             ExpectSheet "bend_radius", 1.0#
4358             ExpectSheet "k_factor", 0.44#
4359             ExpectSheet "thickness", 2.0#
        Case 61
4361             ExpectSheet "bend_radius", 1.0#
4362             ExpectSheet "k_factor", 0.44#
4363             ExpectSheet "thickness", 2.0#
        Case 62
4365             ExpectBound 0, -1, 0.0#
4366             ExpectBound 1, -1, 0.0#
4367             ExpectBound 2, -1, 0.0#
4368             ExpectBound 2, 1, 20.0#
4369             ExpectSheet "bend_radius", 1.0#
4370             ExpectSheet "k_factor", 0.44#
4371             ExpectSheet "thickness", 2.0#
        Case 63
4373             ExpectVolume 15428.32#
4374             ExpectSheet "bend_radius", 1.0#
4375             ExpectSheet "k_factor", 0.44#
4376             ExpectSheet "thickness", 2.0#
        Case 64
4378             ExpectVolume 15428.32#
4379             ExpectSheet "bend_radius", 1.0#
4380             ExpectSheet "k_factor", 0.44#
4381             ExpectSheet "thickness", 2.0#
        Case 65
4383             ExpectVolume 15428.32#
4384             ExpectSheet "bend_radius", 1.0#
4385             ExpectSheet "k_factor", 0.44#
4386             ExpectSheet "thickness", 2.0#
        Case 66
4388             ExpectVolume 15428.32#
4389             ExpectSheet "bend_radius", 1.0#
4390             ExpectSheet "k_factor", 0.44#
4391             ExpectSheet "thickness", 2.0#
        Case 67
4393             ExpectVolume 11996.14#
4394             ExpectBound 0, -1, 0.0#
4395             ExpectBound 1, -1, 0.0#
4396             ExpectBound 2, -1, 0.0#
4397             ExpectBound 0, 1, 100.0#
4398             ExpectBound 1, 1, 60.0#
4399             ExpectBound 2, 1, 2.0#
4400             ExpectSheet "bend_radius", 1.0#
4401             ExpectSheet "k_factor", 0.44#
4402             ExpectSheet "thickness", 2.0#
        Case 68
4404             ExpectVolume 11989.27#
4405             ExpectBound 0, -1, 0.0#
4406             ExpectBound 1, -1, 0.0#
4407             ExpectBound 2, -1, 0.0#
4408             ExpectBound 0, 1, 100.0#
4409             ExpectBound 1, 1, 60.0#
4410             ExpectBound 2, 1, 2.0#
4411             ExpectSheet "bend_radius", 1.0#
4412             ExpectSheet "k_factor", 0.44#
4413             ExpectSheet "thickness", 2.0#
        Case 69
4415             ExpectVolume 11984.55#
4416             ExpectBound 0, -1, 0.0#
4417             ExpectBound 1, -1, 0.0#
4418             ExpectBound 2, -1, 0.0#
4419             ExpectBound 0, 1, 100.0#
4420             ExpectBound 1, 1, 60.0#
4421             ExpectBound 2, 1, 2.0#
4422             ExpectSheet "bend_radius", 1.0#
4423             ExpectSheet "k_factor", 0.44#
4424             ExpectSheet "thickness", 2.0#
        Case 70
4426             ExpectVolume 11943.45#
4427             ExpectBound 0, -1, 0.0#
4428             ExpectBound 1, -1, 0.0#
4429             ExpectBound 2, -1, 0.0#
4430             ExpectBound 0, 1, 100.0#
4431             ExpectBound 1, 1, 60.0#
4432             ExpectBound 2, 1, 2.0#
4433             ExpectSheet "bend_radius", 1.0#
4434             ExpectSheet "k_factor", 0.44#
4435             ExpectSheet "thickness", 2.0#
        Case 71
4437             ExpectVolume 11830.35#
4438             ExpectBound 0, -1, 0.0#
4439             ExpectBound 1, -1, 0.0#
4440             ExpectBound 2, -1, 0.0#
4441             ExpectBound 0, 1, 100.0#
4442             ExpectBound 1, 1, 60.0#
4443             ExpectBound 2, 1, 2.0#
4444             ExpectSheet "bend_radius", 1.0#
4445             ExpectSheet "k_factor", 0.44#
4446             ExpectSheet "thickness", 2.0#
        Case 72
4448             ExpectVolume 11660.71#
4449             ExpectBound 0, -1, 0.0#
4450             ExpectBound 1, -1, 0.0#
4451             ExpectBound 2, -1, 0.0#
4452             ExpectBound 0, 1, 100.0#
4453             ExpectBound 1, 1, 60.0#
4454             ExpectBound 2, 1, 2.0#
4455             ExpectSheet "bend_radius", 1.0#
4456             ExpectSheet "k_factor", 0.44#
4457             ExpectSheet "thickness", 2.0#
        Case 73
4459             ExpectVolume 11660.71#
4460             ExpectBound 0, -1, 0.0#
4461             ExpectBound 1, -1, 0.0#
4462             ExpectBound 2, -1, 0.0#
4463             ExpectBound 0, 1, 100.0#
4464             ExpectBound 1, 1, 60.0#
4465             ExpectBound 2, 1, 2.0#
4466             ExpectSheet "bend_radius", 1.0#
4467             ExpectSheet "k_factor", 0.44#
4468             ExpectSheet "thickness", 2.0#
        Case 97
4470             ExpectVolume 792.06#
4471             ExpectBound 0, -1, -11.0#
4472             ExpectBound 1, -1, -0.997#
4473             ExpectBound 2, -1, -11.0#
4474             ExpectBound 0, 1, 11.0#
4475             ExpectBound 1, 1, 20.997#
4476             ExpectBound 2, 1, 11.0#
        Case 98
4478             ExpectVolume 792.06#
4479             ExpectBound 0, -1, -11.0#
4480             ExpectBound 1, -1, -20.997#
4481             ExpectBound 2, -1, -11.0#
4482             ExpectBound 0, 1, 11.0#
4483             ExpectBound 1, 1, 0.997#
4484             ExpectBound 2, 1, 11.0#
        Case 99
4486             ExpectVolume 792.06#
4487             ExpectBound 0, -1, -11.0#
4488             ExpectBound 1, -1, -0.997#
4489             ExpectBound 2, -1, -11.0#
4490             ExpectBound 0, 1, 11.0#
4491             ExpectBound 1, 1, 20.997#
4492             ExpectBound 2, 1, 11.0#
        Case 100
4494             ExpectVolume 792.06#
4495             ExpectBound 0, -1, -11.0#
4496             ExpectBound 1, -1, -0.997#
4497             ExpectBound 2, -1, -11.0#
4498             ExpectBound 0, 1, 11.0#
4499             ExpectBound 1, 1, 20.997#
4500             ExpectBound 2, 1, 11.0#
        Case 101
4502             ExpectVolume 792.06#
4503             ExpectBound 0, -1, -11.0#
4504             ExpectBound 1, -1, -0.997#
4505             ExpectBound 2, -1, -11.0#
4506             ExpectBound 0, 1, 11.0#
4507             ExpectBound 1, 1, 20.997#
4508             ExpectBound 2, 1, 11.0#
        Case 102
4510             ExpectVolume 1580.51#
4511             ExpectBound 1, -1, -1.0#
4512             ExpectBound 1, 1, 1.0#
4513             ExpectSize 0, 59.512#
4514             ExpectSize 1, 2.0#
4515             ExpectSize 2, 57.023#
        Case 103
4517             ExpectBound 1, -1, -0.997#
4518             ExpectBound 1, 1, 20.998#
4519             ExpectSize 0, 28.612#
4520             ExpectSize 1, 21.995#
4521             ExpectSize 2, 28.173#
        Case 104
4523             ExpectBound 0, -1, -11.0#
4524             ExpectBound 1, -1, -0.997#
4525             ExpectBound 2, -1, -11.0#
4526             ExpectBound 0, 1, 11.0#
4527             ExpectBound 2, 1, 11.0#
        Case 105
4529             ExpectVolume 9608.63#
4530             ExpectBound 0, -1, 0.0#
4531             ExpectBound 1, -1, 0.0#
4532             ExpectBound 2, -1, 0.0#
4533             ExpectBound 0, 1, 40.0#
4534             ExpectBound 1, 1, 30.0#
4535             ExpectBound 2, 1, 30.0#
    End Select
4537     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
4541     Select Case index
        Case 49: CandidateCount = 3
        Case 50: CandidateCount = 3
        Case 51: CandidateCount = 3
        Case 52: CandidateCount = 3
        Case 53: CandidateCount = 3
        Case 54: CandidateCount = 3
        Case 55: CandidateCount = 4
        Case 56: CandidateCount = 4
        Case 60: CandidateCount = 4
        Case 61: CandidateCount = 4
        Case 62: CandidateCount = 3
        Case 86: CandidateCount = 5
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
4558     Select Case index
        Case 49
4560             If number = 1 Then CandidateName = "getcorner-as-object"
4561             If number = 2 Then CandidateName = "collected-corners-readback"
4562             If number = 3 Then CandidateName = "no-readback"
        Case 50
4564             If number = 1 Then CandidateName = "getcorner-as-object"
4565             If number = 2 Then CandidateName = "collected-corners-readback"
4566             If number = 3 Then CandidateName = "no-readback"
        Case 51
4568             If number = 1 Then CandidateName = "getcorner-as-object"
4569             If number = 2 Then CandidateName = "collected-corners-readback"
4570             If number = 3 Then CandidateName = "no-readback"
        Case 52
4572             If number = 1 Then CandidateName = "getcorner-as-object"
4573             If number = 2 Then CandidateName = "collected-corners-readback"
4574             If number = 3 Then CandidateName = "no-readback"
        Case 53
4576             If number = 1 Then CandidateName = "getcorner-as-object"
4577             If number = 2 Then CandidateName = "collected-corners-readback"
4578             If number = 3 Then CandidateName = "no-readback"
        Case 54
4580             If number = 1 Then CandidateName = "getcorner-as-object"
4581             If number = 2 Then CandidateName = "collected-corners-readback"
4582             If number = 3 Then CandidateName = "no-readback"
        Case 55
4584             If number = 1 Then CandidateName = "reverse-false"
4585             If number = 2 Then CandidateName = "reverse-true"
4586             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4587             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
4589             If number = 1 Then CandidateName = "reverse-false"
4590             If number = 2 Then CandidateName = "reverse-true"
4591             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4592             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
4594             If number = 1 Then CandidateName = "reverse-false"
4595             If number = 2 Then CandidateName = "reverse-true"
4596             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4597             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
4599             If number = 1 Then CandidateName = "reverse-false"
4600             If number = 2 Then CandidateName = "reverse-true"
4601             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4602             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
4604             If number = 1 Then CandidateName = "getcorner-as-object"
4605             If number = 2 Then CandidateName = "collected-corners-readback"
4606             If number = 3 Then CandidateName = "no-readback"
        Case 86
4608             If number = 1 Then CandidateName = "edge-distance-align1"
4609             If number = 2 Then CandidateName = "edge-distance-align2"
4610             If number = 3 Then CandidateName = "face-distance-align1"
4611             If number = 4 Then CandidateName = "face-distance-align2"
4612             If number = 5 Then CandidateName = "face-distance-flip"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
4617     Select Case index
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
4729     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4733     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4739     Select Case index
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
4815             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4816             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
4818             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4819             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
4821             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4822             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
4824             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4825             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
4827             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4828             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
4830             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4831             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
4833             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4834             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
4836             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4837             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
4839             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4840             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
4842             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4843             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
4845             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4846             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
4848             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4849             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
4851             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4852             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
4854             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4855             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
4857             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4858             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
4860             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4861             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
4863             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4864             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
4866             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4867             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
4869             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4870             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
4872             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4873             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
4875             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4876             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
4878             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4879             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
4881             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4882             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
4893             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
4898     Select Case index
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
4931     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4934     doc.ClearSelection2 True
4935     StartSketch "XY", Nothing, 0.0#
4936     p = LocalPoint(0.0#, 0.0#, 0.0#)
4937     q = p
4938     p(0) = p(0) - 0.01#
4939     p(1) = p(1) - 0.015#
4940     q(0) = q(0) + 0.01#
4941     q(1) = q(1) + 0.015#
4942     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4943     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4945     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4946     EndEntity
4947     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4948     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4949     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4951     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4953     doc.SketchManager.InsertSketch True
4954     Set feature = NewestFeature()
4955     Remember "0", feature
4956     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4959     doc.ClearSelection2 True
4960     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4962     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4964     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4965     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4973     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4976     doc.ClearSelection2 True
4977     StartSketch "XY", Nothing, 0.0#
4978     p = LocalPoint(0.0#, 0.0#, 0.0#)
4979     q = p
4980     p(0) = p(0) - 0.01#
4981     p(1) = p(1) - 0.015#
4982     q(0) = q(0) + 0.01#
4983     q(1) = q(1) + 0.015#
4984     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4985     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4987     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4988     EndEntity
4989     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4990     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4991     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4993     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4995     doc.SketchManager.InsertSketch True
4996     Set feature = NewestFeature()
4997     Remember "0", feature
4998     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5001     doc.ClearSelection2 True
5002     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5004     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5006     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5007     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5016     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5019     doc.ClearSelection2 True
5020     StartSketch "XZ", Nothing, 0.0#
5021     p = LocalPoint(0.02#, 0.0#, 0.0#)
5022     q = LocalPoint(0.03#, 0.0#, 0.04#)
5023     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5024     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5026     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5027     EndEntity
5028     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5029     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5030     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5032     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5034     doc.SketchManager.InsertSketch True
5035     Set feature = NewestFeature()
5036     Remember "0", feature
5037     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5040     doc.ClearSelection2 True
5041     Set feature = Ref("last")
5042     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5044     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5046     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5048     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5050     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5051     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5060     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5063     doc.ClearSelection2 True
5064     StartSketch "XZ", Nothing, 0.0#
5065     p = LocalPoint(0.02#, 0.0#, 0.0#)
5066     q = LocalPoint(0.03#, 0.0#, 0.04#)
5067     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5068     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5070     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5071     EndEntity
5072     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5073     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5074     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5076     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5078     doc.SketchManager.InsertSketch True
5079     Set feature = NewestFeature()
5080     Remember "0", feature
5081     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5082     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5084     doc.ClearSelection2 True
5085     Set feature = Ref("last")
5086     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5088     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5090     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5092     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5094     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5095     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5104     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5107     doc.ClearSelection2 True
5108     StartSketch "XY", Nothing, 0.0#
5109     p = LocalPoint(0.0#, 0.0#, 0.0#)
5110     q = p
5111     p(0) = p(0) - 0.01#
5112     p(1) = p(1) - 0.015#
5113     q(0) = q(0) + 0.01#
5114     q(1) = q(1) + 0.015#
5115     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5116     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5118     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5119     EndEntity
5120     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5121     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5122     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5124     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5126     doc.SketchManager.InsertSketch True
5127     Set feature = NewestFeature()
5128     Remember "0", feature
5129     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5132     doc.ClearSelection2 True
5133     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5135     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5137     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5138     Remember "1", feature
5139     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5142     doc.ClearSelection2 True
5143     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5144     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5146     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5147     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5156     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5159     doc.ClearSelection2 True
5160     StartSketch "XY", Nothing, 0.0#
5161     p = LocalPoint(0.0#, 0.0#, 0.0#)
5162     q = p
5163     p(0) = p(0) - 0.01#
5164     p(1) = p(1) - 0.015#
5165     q(0) = q(0) + 0.01#
5166     q(1) = q(1) + 0.015#
5167     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5168     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5170     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5171     EndEntity
5172     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5173     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5174     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5176     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5178     doc.SketchManager.InsertSketch True
5179     Set feature = NewestFeature()
5180     Remember "0", feature
5181     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5184     doc.ClearSelection2 True
5185     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5187     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5189     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5190     Remember "1", feature
5191     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5192     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5194     doc.ClearSelection2 True
5195     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5196     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5198     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5199     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5207     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5208     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5210     doc.ClearSelection2 True
5211     StartSketch "XY", Nothing, 0.0#
5212     p = LocalPoint(0.0#, 0.0#, 0.0#)
5213     q = p
5214     p(0) = p(0) - 0.01#
5215     p(1) = p(1) - 0.015#
5216     q(0) = q(0) + 0.01#
5217     q(1) = q(1) + 0.015#
5218     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5219     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5221     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5222     EndEntity
5223     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5224     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5225     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5227     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5229     doc.SketchManager.InsertSketch True
5230     Set feature = NewestFeature()
5231     Remember "0", feature
5232     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5235     doc.ClearSelection2 True
5236     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5238     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5240     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5241     Remember "1", feature
5242     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5245     doc.ClearSelection2 True
5246     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5248     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5249     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5250     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5258     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5261     doc.ClearSelection2 True
5262     StartSketch "XY", Nothing, 0.0#
5263     p = LocalPoint(0.0#, 0.0#, 0.0#)
5264     q = p
5265     p(0) = p(0) - 0.01#
5266     p(1) = p(1) - 0.015#
5267     q(0) = q(0) + 0.01#
5268     q(1) = q(1) + 0.015#
5269     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5270     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5272     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5273     EndEntity
5274     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5275     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5276     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5278     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5280     doc.SketchManager.InsertSketch True
5281     Set feature = NewestFeature()
5282     Remember "0", feature
5283     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5286     doc.ClearSelection2 True
5287     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5289     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5291     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5292     Remember "1", feature
5293     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5296     doc.ClearSelection2 True
5297     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5299     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5300     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5301     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5309     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5312     doc.ClearSelection2 True
5313     StartSketch "XY", Nothing, 0.0#
5314     p = LocalPoint(0.0#, 0.0#, 0.0#)
5315     q = p
5316     p(0) = p(0) - 0.01#
5317     p(1) = p(1) - 0.015#
5318     q(0) = q(0) + 0.01#
5319     q(1) = q(1) + 0.015#
5320     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5321     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5323     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5324     EndEntity
5325     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5326     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5327     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5329     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5331     doc.SketchManager.InsertSketch True
5332     Set feature = NewestFeature()
5333     Remember "0", feature
5334     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5335     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5337     doc.ClearSelection2 True
5338     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5340     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5342     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5343     Remember "1", feature
5344     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5347     doc.ClearSelection2 True
5348     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5349     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5351     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5352     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5353     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5363     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5366     doc.ClearSelection2 True
5367     StartSketch "XY", Nothing, 0.0#
5368     p = LocalPoint(0.0#, 0.0#, 0.0#)
5369     q = p
5370     p(0) = p(0) - 0.01#
5371     p(1) = p(1) - 0.015#
5372     q(0) = q(0) + 0.01#
5373     q(1) = q(1) + 0.015#
5374     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5375     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5377     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5378     EndEntity
5379     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5380     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5381     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5383     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5385     doc.SketchManager.InsertSketch True
5386     Set feature = NewestFeature()
5387     Remember "0", feature
5388     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5391     doc.ClearSelection2 True
5392     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5394     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5396     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5397     Remember "1", feature
5398     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5401     doc.ClearSelection2 True
5402     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5403     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5404     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5405     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5407     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5408     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5409     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5410     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5411     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5421     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5424     doc.ClearSelection2 True
5425     StartSketch "XY", Nothing, 0.0#
5426     p = LocalPoint(0.0#, 0.0#, 0.0#)
5427     q = p
5428     p(0) = p(0) - 0.01#
5429     p(1) = p(1) - 0.015#
5430     q(0) = q(0) + 0.01#
5431     q(1) = q(1) + 0.015#
5432     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5433     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5435     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5436     EndEntity
5437     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5438     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5439     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5441     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5443     doc.SketchManager.InsertSketch True
5444     Set feature = NewestFeature()
5445     Remember "0", feature
5446     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5449     doc.ClearSelection2 True
5450     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5452     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5454     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5455     Remember "1", feature
5456     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5459     doc.ClearSelection2 True
5460     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5461     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5462     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5463     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5465     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5466     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5467     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5468     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5469     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5477     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5478     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5480     doc.ClearSelection2 True
5481     StartSketch "XY", Nothing, 0.0#
5482     p = LocalPoint(0.0#, 0.0#, 0.0#)
5483     q = p
5484     p(0) = p(0) - 0.01#
5485     p(1) = p(1) - 0.015#
5486     q(0) = q(0) + 0.01#
5487     q(1) = q(1) + 0.015#
5488     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5489     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5491     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5492     EndEntity
5493     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5494     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5495     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5497     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5499     doc.SketchManager.InsertSketch True
5500     Set feature = NewestFeature()
5501     Remember "0", feature
5502     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5503     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5505     doc.ClearSelection2 True
5506     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5508     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5510     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5511     Remember "1", feature
5512     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5515     doc.ClearSelection2 True
5516     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5518     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5519     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5520     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5528     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5531     doc.ClearSelection2 True
5532     StartSketch "XY", Nothing, 0.0#
5533     p = LocalPoint(0.0#, 0.0#, 0.0#)
5534     q = p
5535     p(0) = p(0) - 0.01#
5536     p(1) = p(1) - 0.015#
5537     q(0) = q(0) + 0.01#
5538     q(1) = q(1) + 0.015#
5539     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5540     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5542     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5543     EndEntity
5544     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5545     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5546     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5548     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5550     doc.SketchManager.InsertSketch True
5551     Set feature = NewestFeature()
5552     Remember "0", feature
5553     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5556     doc.ClearSelection2 True
5557     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5559     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5561     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5562     Remember "1", feature
5563     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5564     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5566     doc.ClearSelection2 True
5567     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5569     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5570     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5571     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5579     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5580     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5582     doc.ClearSelection2 True
5583     StartSketch "XY", Nothing, 0.0#
5584     p = LocalPoint(0.0#, 0.0#, 0.0#)
5585     q = p
5586     p(0) = p(0) - 0.01#
5587     p(1) = p(1) - 0.015#
5588     q(0) = q(0) + 0.01#
5589     q(1) = q(1) + 0.015#
5590     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5591     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5593     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5594     EndEntity
5595     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5596     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5597     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5599     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5601     doc.SketchManager.InsertSketch True
5602     Set feature = NewestFeature()
5603     Remember "0", feature
5604     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5607     doc.ClearSelection2 True
5608     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5610     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5612     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5613     Remember "1", feature
5614     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5617     doc.ClearSelection2 True
5618     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5619     If swMajor >= 34 Then
5620         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5622         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5625         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5627     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5628     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5636     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5639     doc.ClearSelection2 True
5640     StartSketch "XY", Nothing, 0.0#
5641     p = LocalPoint(0.0#, 0.0#, 0.0#)
5642     q = p
5643     p(0) = p(0) - 0.01#
5644     p(1) = p(1) - 0.015#
5645     q(0) = q(0) + 0.01#
5646     q(1) = q(1) + 0.015#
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
5661     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5664     doc.ClearSelection2 True
5665     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5667     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5669     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5670     Remember "1", feature
5671     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5672     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5674     doc.ClearSelection2 True
5675     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5676     If swMajor >= 34 Then
5677         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5679         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5682         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5684     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5685     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5693     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5696     doc.ClearSelection2 True
5697     StartSketch "XY", Nothing, 0.0#
5698     p = LocalPoint(0.0#, 0.0#, 0.0#)
5699     q = p
5700     p(0) = p(0) - 0.01#
5701     p(1) = p(1) - 0.015#
5702     q(0) = q(0) + 0.01#
5703     q(1) = q(1) + 0.015#
5704     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5705     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5707     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5708     EndEntity
5709     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5710     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5711     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5713     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5715     doc.SketchManager.InsertSketch True
5716     Set feature = NewestFeature()
5717     Remember "0", feature
5718     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5719     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5721     doc.ClearSelection2 True
5722     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5724     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5726     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5727     Remember "1", feature
5728     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5731     doc.ClearSelection2 True
5732     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5733     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5734     Remember "2", feature
End Sub

Private Sub Build16()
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
5767     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5768     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5770     doc.ClearSelection2 True
5771     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5773     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5775     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5776     Remember "1", feature
5777     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5778     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5780     doc.ClearSelection2 True
5781     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5782     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5783     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5791     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5794     doc.ClearSelection2 True
5795     StartSketch "XY", Nothing, 0.0#
5796     p = LocalPoint(0.0#, 0.0#, 0.0#)
5797     q = p
5798     p(0) = p(0) - 0.01#
5799     p(1) = p(1) - 0.015#
5800     q(0) = q(0) + 0.01#
5801     q(1) = q(1) + 0.015#
5802     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5803     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5805     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5806     EndEntity
5807     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5808     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5809     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5811     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5813     doc.SketchManager.InsertSketch True
5814     Set feature = NewestFeature()
5815     Remember "0", feature
5816     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5819     doc.ClearSelection2 True
5820     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5822     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5824     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5825     Remember "1", feature
5826     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
5827     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5829     doc.ClearSelection2 True
5830     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5832     doc.InsertFeatureShell 0.0015#, False
5833     Set feature = NewestFeature()
5834     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5836     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5837     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5845     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5848     doc.ClearSelection2 True
5849     StartSketch "XY", Nothing, 0.0#
5850     p = LocalPoint(0.0#, 0.0#, 0.0#)
5851     q = p
5852     p(0) = p(0) - 0.01#
5853     p(1) = p(1) - 0.015#
5854     q(0) = q(0) + 0.01#
5855     q(1) = q(1) + 0.015#
5856     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5857     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5859     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5860     EndEntity
5861     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5862     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5863     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5865     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5867     doc.SketchManager.InsertSketch True
5868     Set feature = NewestFeature()
5869     Remember "0", feature
5870     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5871     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5873     doc.ClearSelection2 True
5874     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5876     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5878     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5879     Remember "1", feature
5880     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
5881     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5883     doc.ClearSelection2 True
5884     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5886     doc.InsertFeatureShell 0.002#, False
5887     Set feature = NewestFeature()
5888     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5890     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5891     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5902     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5905     doc.ClearSelection2 True
5906     StartSketch "XY", Nothing, 0.0#
5907     p = LocalPoint(0.0#, 0.0#, 0.0#)
5908     q = LocalPoint(0.06#, 0.04#, 0.0#)
5909     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5910     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5912     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5913     EndEntity
5914     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5915     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5916     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5918     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5920     doc.SketchManager.InsertSketch True
5921     Set feature = NewestFeature()
5922     Remember "0", feature
5923     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5926     doc.ClearSelection2 True
5927     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5929     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5931     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5932     Remember "1", feature
5933     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5936     doc.ClearSelection2 True
5937     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5938     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5940     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5941     Remember "hole", feature
5942     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5945     doc.ClearSelection2 True
5946     Set axis1 = WorldAxis(1, 0, 0)
5947     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5949     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5951     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5953     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5954     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5956     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5958     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5959     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5970     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5973     doc.ClearSelection2 True
5974     StartSketch "XY", Nothing, 0.0#
5975     p = LocalPoint(0.0#, 0.0#, 0.0#)
5976     q = LocalPoint(0.06#, 0.04#, 0.0#)
5977     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5978     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5980     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5981     EndEntity
5982     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5983     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5984     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5986     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5988     doc.SketchManager.InsertSketch True
5989     Set feature = NewestFeature()
5990     Remember "0", feature
5991     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5992     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5994     doc.ClearSelection2 True
5995     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5997     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5999     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6000     Remember "1", feature
6001     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6002     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6004     doc.ClearSelection2 True
6005     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6006     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6008     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6009     Remember "hole", feature
6010     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6013     doc.ClearSelection2 True
6014     Set axis1 = WorldAxis(1, 0, 0)
6015     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6017     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6019     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6021     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6022     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6024     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6026     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6027     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6036     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6039     doc.ClearSelection2 True
6040     StartSketch "XY", Nothing, 0.0#
6041     p = LocalPoint(0.0#, 0.0#, 0.0#)
6042     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6043     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6045     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6046     EndEntity
6047     Require segment, "Sketch entity creation failed"
6048     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6050     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6052     doc.SketchManager.InsertSketch True
6053     Set feature = NewestFeature()
6054     Remember "0", feature
6055     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6058     doc.ClearSelection2 True
6059     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6061     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6063     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6064     Remember "1", feature
6065     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6066     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6068     doc.ClearSelection2 True
6069     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6070     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6072     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6073     Remember "hole", feature
6074     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6077     doc.ClearSelection2 True
6078     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6080     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6082     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6083     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6085     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6087     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6088     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6097     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6100     doc.ClearSelection2 True
6101     StartSketch "XY", Nothing, 0.0#
6102     p = LocalPoint(0.0#, 0.0#, 0.0#)
6103     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6104     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6106     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6107     EndEntity
6108     Require segment, "Sketch entity creation failed"
6109     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6111     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6113     doc.SketchManager.InsertSketch True
6114     Set feature = NewestFeature()
6115     Remember "0", feature
6116     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6119     doc.ClearSelection2 True
6120     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6122     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6124     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6125     Remember "1", feature
6126     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6129     doc.ClearSelection2 True
6130     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6131     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6133     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6134     Remember "hole", feature
6135     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6138     doc.ClearSelection2 True
6139     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6141     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6143     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6144     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6146     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6148     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6149     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6157     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6160     doc.ClearSelection2 True
6161     StartSketch "XY", Nothing, 0.0#
6162     p = LocalPoint(0.0#, 0.0#, 0.0#)
6163     q = p
6164     p(0) = p(0) - 0.01#
6165     p(1) = p(1) - 0.015#
6166     q(0) = q(0) + 0.01#
6167     q(1) = q(1) + 0.015#
6168     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6169     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6171     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6172     EndEntity
6173     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6174     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6175     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6177     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6179     doc.SketchManager.InsertSketch True
6180     Set feature = NewestFeature()
6181     Remember "0", feature
6182     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6185     doc.ClearSelection2 True
6186     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6188     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6190     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6191     Remember "1", feature
6192     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6195     doc.ClearSelection2 True
6196     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6197     p = LocalPoint(0.0#, 0.015#, 0.005#)
6198     q = p
6199     p(0) = p(0) - 0.0025#
6200     p(1) = p(1) - 0.0025#
6201     q(0) = q(0) + 0.0025#
6202     q(1) = q(1) + 0.0025#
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
6216     Remember "boss_profile", feature
6217     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6220     doc.ClearSelection2 True
6221     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6223     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6225     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6226     Remember "boss", feature
6227     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6230     doc.ClearSelection2 True
6231     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6233     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6235     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6236     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6238     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6240     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6241     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6249     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6250     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6252     doc.ClearSelection2 True
6253     StartSketch "XY", Nothing, 0.0#
6254     p = LocalPoint(0.0#, 0.0#, 0.0#)
6255     q = p
6256     p(0) = p(0) - 0.01#
6257     p(1) = p(1) - 0.015#
6258     q(0) = q(0) + 0.01#
6259     q(1) = q(1) + 0.015#
6260     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6261     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6263     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6264     EndEntity
6265     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6266     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6267     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6269     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6271     doc.SketchManager.InsertSketch True
6272     Set feature = NewestFeature()
6273     Remember "0", feature
6274     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6277     doc.ClearSelection2 True
6278     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6280     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6282     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6283     Remember "1", feature
6284     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6287     doc.ClearSelection2 True
6288     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6289     p = LocalPoint(0.0#, 0.015#, 0.005#)
6290     q = p
6291     p(0) = p(0) - 0.003#
6292     p(1) = p(1) - 0.0025#
6293     q(0) = q(0) + 0.003#
6294     q(1) = q(1) + 0.0025#
6295     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6296     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6298     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6299     EndEntity
6300     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6301     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6302     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6304     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6306     doc.SketchManager.InsertSketch True
6307     Set feature = NewestFeature()
6308     Remember "boss_profile", feature
6309     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6312     doc.ClearSelection2 True
6313     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6315     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6317     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6318     Remember "boss", feature
6319     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6322     doc.ClearSelection2 True
6323     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6325     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6327     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6328     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6330     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6332     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6333     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6342     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6345     doc.ClearSelection2 True
6346     StartSketch "XY", Nothing, 0.0#
6347     p = LocalPoint(0.0#, 0.0#, 0.0#)
6348     q = LocalPoint(0.03#, 0.0#, 0.0#)
6349     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6350     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6352     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6353     EndEntity
6354     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6356     segment.ConstructionGeometry = False
6357     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6358     p = LocalPoint(0.03#, 0.0#, 0.0#)
6359     q = LocalPoint(0.04#, 0.01#, 0.0#)
6360     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6361     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6362     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6364     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6365     EndEntity
6366     Require segment, "Sketch entity creation failed"
6367     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6368     p = LocalPoint(0.04#, 0.01#, 0.0#)
6369     q = LocalPoint(0.04#, 0.03#, 0.0#)
6370     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6371     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6373     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6374     EndEntity
6375     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6377     segment.ConstructionGeometry = False
6378     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6380     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6382     doc.SketchManager.InsertSketch True
6383     Set feature = NewestFeature()
6384     Remember "path", feature
6385     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6388     doc.ClearSelection2 True
6389     StartSketch "YZ", Nothing, 0.0#
6390     p = LocalPoint(0.0#, 0.0#, 0.0#)
6391     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6392     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6394     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6395     EndEntity
6396     Require segment, "Sketch entity creation failed"
6397     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6399     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6401     doc.SketchManager.InsertSketch True
6402     Set feature = NewestFeature()
6403     Remember "profile", feature
6404     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6407     doc.ClearSelection2 True
6408     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6410     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6411     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6413     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6415     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6416     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6425     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6426     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6428     doc.ClearSelection2 True
6429     StartSketch "XY", Nothing, 0.0#
6430     p = LocalPoint(0.0#, 0.0#, 0.0#)
6431     q = LocalPoint(0.03#, 0.0#, 0.0#)
6432     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6433     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6435     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6436     EndEntity
6437     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6439     segment.ConstructionGeometry = False
6440     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6441     p = LocalPoint(0.03#, 0.0#, 0.0#)
6442     q = LocalPoint(0.04#, 0.01#, 0.0#)
6443     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6444     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6445     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6447     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6448     EndEntity
6449     Require segment, "Sketch entity creation failed"
6450     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6451     p = LocalPoint(0.04#, 0.01#, 0.0#)
6452     q = LocalPoint(0.04#, 0.03#, 0.0#)
6453     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6454     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6456     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6457     EndEntity
6458     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6460     segment.ConstructionGeometry = False
6461     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6463     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6465     doc.SketchManager.InsertSketch True
6466     Set feature = NewestFeature()
6467     Remember "path", feature
6468     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6471     doc.ClearSelection2 True
6472     StartSketch "YZ", Nothing, 0.0#
6473     p = LocalPoint(0.0#, 0.0#, 0.0#)
6474     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6475     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6477     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6478     EndEntity
6479     Require segment, "Sketch entity creation failed"
6480     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6482     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6484     doc.SketchManager.InsertSketch True
6485     Set feature = NewestFeature()
6486     Remember "profile", feature
6487     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6490     doc.ClearSelection2 True
6491     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6493     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6494     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6496     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6498     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6499     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6508     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6509     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6511     doc.ClearSelection2 True
6512     StartSketch "XY", Nothing, 0.0#
6513     p = LocalPoint(0.0#, 0.0#, 0.0#)
6514     q = p
6515     p(0) = p(0) - 0.01#
6516     p(1) = p(1) - 0.01#
6517     q(0) = q(0) + 0.01#
6518     q(1) = q(1) + 0.01#
6519     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6520     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6522     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6523     EndEntity
6524     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6525     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6526     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6528     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6530     doc.SketchManager.InsertSketch True
6531     Set feature = NewestFeature()
6532     Remember "bottom", feature
6533     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6536     doc.ClearSelection2 True
6537     StartSketch "XY", Nothing, 0.03#
6538     p = LocalPoint(0.0#, 0.0#, 0.03#)
6539     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6540     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6542     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6543     EndEntity
6544     Require segment, "Sketch entity creation failed"
6545     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6547     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6549     doc.SketchManager.InsertSketch True
6550     Set feature = NewestFeature()
6551     Remember "top", feature
6552     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6555     doc.ClearSelection2 True
6556     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6558     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6559     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6561     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6563     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6564     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6573     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6576     doc.ClearSelection2 True
6577     StartSketch "XY", Nothing, 0.0#
6578     p = LocalPoint(0.0#, 0.0#, 0.0#)
6579     q = p
6580     p(0) = p(0) - 0.01#
6581     p(1) = p(1) - 0.01#
6582     q(0) = q(0) + 0.01#
6583     q(1) = q(1) + 0.01#
6584     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6585     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6587     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6588     EndEntity
6589     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6590     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6591     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6593     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6595     doc.SketchManager.InsertSketch True
6596     Set feature = NewestFeature()
6597     Remember "bottom", feature
6598     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6601     doc.ClearSelection2 True
6602     StartSketch "XY", Nothing, 0.04#
6603     p = LocalPoint(0.0#, 0.0#, 0.04#)
6604     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6605     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6607     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6608     EndEntity
6609     Require segment, "Sketch entity creation failed"
6610     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6612     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6614     doc.SketchManager.InsertSketch True
6615     Set feature = NewestFeature()
6616     Remember "top", feature
6617     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6620     doc.ClearSelection2 True
6621     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6623     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6624     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6626     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6628     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6629     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6638     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6641     doc.ClearSelection2 True
6642     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6644     Set feature = doc.FirstFeature()
6645     Remember "0", feature
6646     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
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
6664     Set widthDimension = lastDimension
6665     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6667     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6669     doc.SketchManager.InsertSketch True
6670     Set feature = NewestFeature()
6671     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6672     Set widthDimension = Nothing
6673     Remember "1", feature
6674     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6677     doc.ClearSelection2 True
6678     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6680     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6682     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6683     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6685     Set display = feature.GetFirstDisplayDimension()
6686     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6688     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6689     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6698     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6701     doc.ClearSelection2 True
6702     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6704     Set feature = doc.FirstFeature()
6705     Remember "0", feature
6706     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6709     doc.ClearSelection2 True
6710     StartSketch "XY", Nothing, 0.0#
6711     p = LocalPoint(0.0#, 0.0#, 0.0#)
6712     q = p
6713     p(0) = p(0) - 0.0125#
6714     p(1) = p(1) - 0.015#
6715     q(0) = q(0) + 0.0125#
6716     q(1) = q(1) + 0.015#
6717     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6718     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6720     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6721     EndEntity
6722     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6723     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6724     Set widthDimension = lastDimension
6725     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6727     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6729     doc.SketchManager.InsertSketch True
6730     Set feature = NewestFeature()
6731     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6732     Set widthDimension = Nothing
6733     Remember "1", feature
6734     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6737     doc.ClearSelection2 True
6738     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6740     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6742     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6743     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6745     Set display = feature.GetFirstDisplayDimension()
6746     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6748     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6749     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6756     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6759     doc.ClearSelection2 True
6760     StartSketch "XY", Nothing, 0.015#
6761     p = LocalPoint(0.0#, 0.0#, 0.015#)
6762     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6763     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6765     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6766     EndEntity
6767     Require segment, "Sketch entity creation failed"
6768     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6770     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6772     doc.SketchManager.InsertSketch True
6773     Set feature = NewestFeature()
6774     Remember "0", feature
6775     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6778     doc.ClearSelection2 True
6779     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6781     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6783     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6784     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6791     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6794     doc.ClearSelection2 True
6795     StartSketch "XY", Nothing, 0.02#
6796     p = LocalPoint(0.0#, 0.0#, 0.02#)
6797     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6798     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6800     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6801     EndEntity
6802     Require segment, "Sketch entity creation failed"
6803     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6805     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6807     doc.SketchManager.InsertSketch True
6808     Set feature = NewestFeature()
6809     Remember "0", feature
6810     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6811     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6813     doc.ClearSelection2 True
6814     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6816     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6818     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6819     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6827     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6830     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6832     doc.SketchManager.Insert3DSketch True
6833     p = Array(0.0#, 0.0#, 0.0#)
6834     q = Array(0.02#, 0.0#, 0.0#)
6835     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6836     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6838     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6839     EndEntity
6840     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6842     segment.ConstructionGeometry = False
6843     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6844     p = Array(0.02#, 0.0#, 0.0#)
6845     q = Array(0.02#, 0.02#, 0.01#)
6846     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6847     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6849     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6850     EndEntity
6851     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6853     segment.ConstructionGeometry = False
6854     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6856     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6858     doc.SketchManager.Insert3DSketch True
6859     Set feature = NewestFeature()
6860     Remember "path", feature
6861     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6864     doc.ClearSelection2 True
6865     StartSketch "YZ", Nothing, 0.0#
6866     p = LocalPoint(0.0#, 0.0#, 0.0#)
6867     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6868     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6870     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6871     EndEntity
6872     Require segment, "Sketch entity creation failed"
6873     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6875     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6877     doc.SketchManager.InsertSketch True
6878     Set feature = NewestFeature()
6879     Remember "profile", feature
6880     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6881     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6883     doc.ClearSelection2 True
6884     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6886     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6887     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6889     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6891     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6892     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6900     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6903     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6905     doc.SketchManager.Insert3DSketch True
6906     p = Array(0.0#, 0.0#, 0.0#)
6907     q = Array(0.02#, 0.0#, 0.0#)
6908     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6909     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6911     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6912     EndEntity
6913     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6915     segment.ConstructionGeometry = False
6916     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6917     p = Array(0.02#, 0.0#, 0.0#)
6918     q = Array(0.02#, 0.02#, 0.015#)
6919     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6920     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6922     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6923     EndEntity
6924     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6926     segment.ConstructionGeometry = False
6927     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6929     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6931     doc.SketchManager.Insert3DSketch True
6932     Set feature = NewestFeature()
6933     Remember "path", feature
6934     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6937     doc.ClearSelection2 True
6938     StartSketch "YZ", Nothing, 0.0#
6939     p = LocalPoint(0.0#, 0.0#, 0.0#)
6940     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6941     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6943     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6944     EndEntity
6945     Require segment, "Sketch entity creation failed"
6946     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6948     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6950     doc.SketchManager.InsertSketch True
6951     Set feature = NewestFeature()
6952     Remember "profile", feature
6953     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6954     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6956     doc.ClearSelection2 True
6957     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6959     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6960     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6962     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6964     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6965     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6974     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6977     doc.ClearSelection2 True
6978     StartSketch "XY", Nothing, 0.0#
6979     p = LocalPoint(0.0#, 0.0#, 0.0#)
6980     q = p
6981     p(0) = p(0) - 0.01#
6982     p(1) = p(1) - 0.015#
6983     q(0) = q(0) + 0.01#
6984     q(1) = q(1) + 0.015#
6985     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6986     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6988     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6989     EndEntity
6990     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6991     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6992     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6994     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6996     doc.SketchManager.InsertSketch True
6997     Set feature = NewestFeature()
6998     Remember "0", feature
6999     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7000     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7002     doc.ClearSelection2 True
7003     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7005     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7007     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7008     Remember "1", feature
7009     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7012     doc.ClearSelection2 True
7013     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7015     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7017     doc.GraphicsRedraw2
7018     Set feature = lastFeature
7019     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7028     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7029     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7031     doc.ClearSelection2 True
7032     StartSketch "XY", Nothing, 0.0#
7033     p = LocalPoint(0.0#, 0.0#, 0.0#)
7034     q = p
7035     p(0) = p(0) - 0.01#
7036     p(1) = p(1) - 0.015#
7037     q(0) = q(0) + 0.01#
7038     q(1) = q(1) + 0.015#
7039     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7040     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7042     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7043     EndEntity
7044     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7045     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7046     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7048     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7050     doc.SketchManager.InsertSketch True
7051     Set feature = NewestFeature()
7052     Remember "0", feature
7053     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7056     doc.ClearSelection2 True
7057     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7059     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7061     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7062     Remember "1", feature
7063     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7066     doc.ClearSelection2 True
7067     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7069     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7071     doc.GraphicsRedraw2
7072     Set feature = lastFeature
7073     Remember "2", feature
7074     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7077     doc.ClearSelection2 True
7078     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7080     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7082     doc.GraphicsRedraw2
7083     Set feature = lastFeature
7084     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7091     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7092     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7094     doc.ClearSelection2 True
7095     StartSketch "XY", Nothing, 0.0#
7096     p = LocalPoint(0.0#, 0.0#, 0.0#)
7097     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7098     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7100     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7101     EndEntity
7102     Require segment, "Sketch entity creation failed"
7103     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7105     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7107     doc.SketchManager.InsertSketch True
7108     Set feature = NewestFeature()
7109     Remember "0", feature
7110     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7111     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7113     doc.ClearSelection2 True
7114     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7116     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7118     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7119     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7127     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7130     doc.ClearSelection2 True
7131     StartSketch "XY", Nothing, 0.0#
7132     p = LocalPoint(0.0#, 0.0#, 0.0#)
7133     q = LocalPoint(0.1#, 0.06#, 0.0#)
7134     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7135     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7137     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7138     EndEntity
7139     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7140     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7141     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7143     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7145     doc.SketchManager.InsertSketch True
7146     Set feature = NewestFeature()
7147     Remember "0", feature
7148     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7151     doc.ClearSelection2 True
7152     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7153     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7161     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7164     doc.ClearSelection2 True
7165     StartSketch "XY", Nothing, 0.0#
7166     p = LocalPoint(0.0#, 0.0#, 0.0#)
7167     q = LocalPoint(0.1#, 0.06#, 0.0#)
7168     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7169     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7171     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7172     EndEntity
7173     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7174     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7175     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7177     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7179     doc.SketchManager.InsertSketch True
7180     Set feature = NewestFeature()
7181     Remember "0", feature
7182     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7185     doc.ClearSelection2 True
7186     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7187     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7196     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7197     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7199     doc.ClearSelection2 True
7200     StartSketch "XY", Nothing, 0.0#
7201     p = LocalPoint(0.0#, 0.0#, 0.0#)
7202     q = LocalPoint(0.1#, 0.06#, 0.0#)
7203     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7204     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7206     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7207     EndEntity
7208     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7209     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7210     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7212     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7214     doc.SketchManager.InsertSketch True
7215     Set feature = NewestFeature()
7216     Remember "0", feature
7217     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7220     doc.ClearSelection2 True
7221     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7222     Remember "1", feature
7223     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7226     doc.ClearSelection2 True
7227     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7228     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7229     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7238     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7239     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7241     doc.ClearSelection2 True
7242     StartSketch "XY", Nothing, 0.0#
7243     p = LocalPoint(0.0#, 0.0#, 0.0#)
7244     q = LocalPoint(0.1#, 0.06#, 0.0#)
7245     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7246     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7248     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7249     EndEntity
7250     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7251     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7252     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7254     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7256     doc.SketchManager.InsertSketch True
7257     Set feature = NewestFeature()
7258     Remember "0", feature
7259     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7260     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7262     doc.ClearSelection2 True
7263     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7264     Remember "1", feature
7265     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7268     doc.ClearSelection2 True
7269     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7270     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7271     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7280     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7281     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7283     doc.ClearSelection2 True
7284     StartSketch "XY", Nothing, 0.0#
7285     p = LocalPoint(0.0#, 0.0#, 0.0#)
7286     q = LocalPoint(0.1#, 0.06#, 0.0#)
7287     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7288     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7290     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7291     EndEntity
7292     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7293     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7294     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7296     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7298     doc.SketchManager.InsertSketch True
7299     Set feature = NewestFeature()
7300     Remember "0", feature
7301     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7302     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7304     doc.ClearSelection2 True
7305     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7306     Remember "1", feature
7307     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7310     doc.ClearSelection2 True
7311     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7312     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7313     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7322     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7325     doc.ClearSelection2 True
7326     StartSketch "XY", Nothing, 0.0#
7327     p = LocalPoint(0.0#, 0.0#, 0.0#)
7328     q = LocalPoint(0.1#, 0.06#, 0.0#)
7329     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7330     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7332     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7333     EndEntity
7334     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7335     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7336     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7338     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7340     doc.SketchManager.InsertSketch True
7341     Set feature = NewestFeature()
7342     Remember "0", feature
7343     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7344     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7346     doc.ClearSelection2 True
7347     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7348     Remember "1", feature
7349     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7352     doc.ClearSelection2 True
7353     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7354     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7355     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7364     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7365     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7367     doc.ClearSelection2 True
7368     StartSketch "XY", Nothing, 0.0#
7369     p = LocalPoint(0.0#, 0.0#, 0.0#)
7370     q = LocalPoint(0.1#, 0.06#, 0.0#)
7371     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7372     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7374     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7375     EndEntity
7376     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7377     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7378     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7380     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7382     doc.SketchManager.InsertSketch True
7383     Set feature = NewestFeature()
7384     Remember "0", feature
7385     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7388     doc.ClearSelection2 True
7389     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7390     Remember "1", feature
7391     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7392     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7394     doc.ClearSelection2 True
7395     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7396     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7397     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7407     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7410     doc.ClearSelection2 True
7411     StartSketch "XY", Nothing, 0.0#
7412     p = LocalPoint(0.0#, 0.0#, 0.0#)
7413     q = LocalPoint(0.1#, 0.06#, 0.0#)
7414     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7415     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7417     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7418     EndEntity
7419     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7420     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7421     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7423     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7425     doc.SketchManager.InsertSketch True
7426     Set feature = NewestFeature()
7427     Remember "0", feature
7428     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7431     doc.ClearSelection2 True
7432     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7433     Remember "1", feature
7434     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7437     doc.ClearSelection2 True
7438     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7439     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7440     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7441     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7451     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7454     doc.ClearSelection2 True
7455     StartSketch "XY", Nothing, 0.0#
7456     p = LocalPoint(0.0#, 0.0#, 0.0#)
7457     q = LocalPoint(0.1#, 0.06#, 0.0#)
7458     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7459     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7461     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7462     EndEntity
7463     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7464     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7465     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7467     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7469     doc.SketchManager.InsertSketch True
7470     Set feature = NewestFeature()
7471     Remember "0", feature
7472     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7475     doc.ClearSelection2 True
7476     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7477     Remember "1", feature
7478     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7481     doc.ClearSelection2 True
7482     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7483     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7484     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7485     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7494     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7497     doc.ClearSelection2 True
7498     StartSketch "XY", Nothing, 0.0#
7499     p = LocalPoint(0.0#, 0.0#, 0.0#)
7500     q = LocalPoint(0.1#, 0.06#, 0.0#)
7501     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7502     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7504     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7505     EndEntity
7506     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7507     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7508     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7510     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7512     doc.SketchManager.InsertSketch True
7513     Set feature = NewestFeature()
7514     Remember "0", feature
7515     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7518     doc.ClearSelection2 True
7519     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7520     Remember "1", feature
7521     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7524     doc.ClearSelection2 True
7525     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7526     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7527     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7540     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7543     doc.ClearSelection2 True
7544     StartSketch "XY", Nothing, 0.0#
7545     p = LocalPoint(0.0#, 0.0#, 0.0#)
7546     q = LocalPoint(0.1#, 0.06#, 0.0#)
7547     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7548     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7550     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7551     EndEntity
7552     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7553     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7554     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7556     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7558     doc.SketchManager.InsertSketch True
7559     Set feature = NewestFeature()
7560     Remember "0", feature
7561     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7564     doc.ClearSelection2 True
7565     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7566     Remember "1", feature
7567     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7570     doc.ClearSelection2 True
7571     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7572     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7573     Set flangeEdges(0) = segment
7574     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7575     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7576     Set flangeEdges(1) = segment
7577     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7578     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7579     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7580     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7589     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7592     doc.ClearSelection2 True
7593     StartSketch "XY", Nothing, 0.0#
7594     p = LocalPoint(0.0#, 0.0#, 0.0#)
7595     q = LocalPoint(0.1#, 0.06#, 0.0#)
7596     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7597     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7599     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7600     EndEntity
7601     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7602     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7603     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7605     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7607     doc.SketchManager.InsertSketch True
7608     Set feature = NewestFeature()
7609     Remember "0", feature
7610     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7613     doc.ClearSelection2 True
7614     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7615     Remember "1", feature
7616     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7619     doc.ClearSelection2 True
7620     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7621     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7622     Set flangeEdges(0) = segment
7623     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7624     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7625     Set flangeEdges(1) = segment
7626     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7627     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7628     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7629     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7638     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7641     doc.ClearSelection2 True
7642     StartSketch "XY", Nothing, 0.0#
7643     p = LocalPoint(0.0#, 0.0#, 0.0#)
7644     q = LocalPoint(0.1#, 0.06#, 0.0#)
7645     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7646     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7648     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7649     EndEntity
7650     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7651     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7652     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7656     doc.SketchManager.InsertSketch True
7657     Set feature = NewestFeature()
7658     Remember "0", feature
7659     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7662     doc.ClearSelection2 True
7663     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7664     Remember "1", feature
7665     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7668     doc.ClearSelection2 True
7669     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7670     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7671     Set flangeEdges(0) = segment
7672     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7673     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7674     Set flangeEdges(1) = segment
7675     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7676     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7677     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7678     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7687     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7690     doc.ClearSelection2 True
7691     StartSketch "XY", Nothing, 0.0#
7692     p = LocalPoint(0.0#, 0.0#, 0.0#)
7693     q = LocalPoint(0.1#, 0.06#, 0.0#)
7694     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7695     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7697     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7698     EndEntity
7699     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7700     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7701     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7703     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7705     doc.SketchManager.InsertSketch True
7706     Set feature = NewestFeature()
7707     Remember "0", feature
7708     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7711     doc.ClearSelection2 True
7712     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7713     Remember "1", feature
7714     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7717     doc.ClearSelection2 True
7718     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7719     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7720     Set flangeEdges(0) = segment
7721     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7722     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7723     Set flangeEdges(1) = segment
7724     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7725     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7726     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7727     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7736     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7739     doc.ClearSelection2 True
7740     StartSketch "XY", Nothing, 0.0#
7741     p = LocalPoint(0.0#, 0.0#, 0.0#)
7742     q = LocalPoint(0.1#, 0.06#, 0.0#)
7743     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7744     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7746     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7747     EndEntity
7748     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7749     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7750     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7752     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7754     doc.SketchManager.InsertSketch True
7755     Set feature = NewestFeature()
7756     Remember "0", feature
7757     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7760     doc.ClearSelection2 True
7761     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7762     Remember "1", feature
7763     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7766     doc.ClearSelection2 True
7767     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7768     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7769     Set flangeEdges(0) = segment
7770     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7771     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7772     Set flangeEdges(1) = segment
7773     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7774     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7775     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7776     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7785     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7788     doc.ClearSelection2 True
7789     StartSketch "XY", Nothing, 0.0#
7790     p = LocalPoint(0.0#, 0.0#, 0.0#)
7791     q = LocalPoint(0.1#, 0.06#, 0.0#)
7792     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7793     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7795     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7796     EndEntity
7797     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7798     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7799     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7801     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7803     doc.SketchManager.InsertSketch True
7804     Set feature = NewestFeature()
7805     Remember "0", feature
7806     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7809     doc.ClearSelection2 True
7810     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7811     Remember "1", feature
7812     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7813     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7815     doc.ClearSelection2 True
7816     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7817     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7818     Set flangeEdges(0) = segment
7819     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7820     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7821     Set flangeEdges(1) = segment
7822     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7823     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
7824     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7825     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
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
7855     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7858     doc.ClearSelection2 True
7859     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7860     Remember "1", feature
7861     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7864     doc.ClearSelection2 True
7865     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7866     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7867     Remember "2", feature
7868     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7871     doc.ClearSelection2 True
7872     p = Array(0.05#, 0.06#, 0.022#)
7873     p(2) = FlangeTop(p(2), 2, 1)
7874     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
7875     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7884     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7887     doc.ClearSelection2 True
7888     StartSketch "XY", Nothing, 0.0#
7889     p = LocalPoint(0.0#, 0.0#, 0.0#)
7890     q = LocalPoint(0.1#, 0.06#, 0.0#)
7891     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7892     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7894     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7895     EndEntity
7896     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7897     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7898     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7900     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7902     doc.SketchManager.InsertSketch True
7903     Set feature = NewestFeature()
7904     Remember "0", feature
7905     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7908     doc.ClearSelection2 True
7909     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7910     Remember "1", feature
7911     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7914     doc.ClearSelection2 True
7915     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7916     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7917     Remember "2", feature
7918     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7921     doc.ClearSelection2 True
7922     p = Array(0.05#, 0.06#, 0.022#)
7923     p(2) = FlangeTop(p(2), 2, 1)
7924     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
7925     Remember "3", feature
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
7946     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7949     doc.ClearSelection2 True
7950     StartSketch "XY", Nothing, 0.0#
7951     p = LocalPoint(0.0#, 0.0#, 0.0#)
7952     q = LocalPoint(0.1#, 0.06#, 0.0#)
7953     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7954     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7956     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7957     EndEntity
7958     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7959     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7960     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7962     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7964     doc.SketchManager.InsertSketch True
7965     Set feature = NewestFeature()
7966     Remember "0", feature
7967     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7970     doc.ClearSelection2 True
7971     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7972     Remember "1", feature
7973     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7976     doc.ClearSelection2 True
7977     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7978     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7979     Remember "2", feature
7980     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7983     doc.ClearSelection2 True
7984     p = Array(0.05#, 0.06#, 0.022#)
7985     p(2) = FlangeTop(p(2), 2, 1)
7986     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
7987     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7996     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7997     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7999     doc.ClearSelection2 True
8000     StartSketch "XY", Nothing, 0.0#
8001     p = LocalPoint(0.0#, 0.0#, 0.0#)
8002     q = LocalPoint(0.1#, 0.06#, 0.0#)
8003     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8004     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8006     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8007     EndEntity
8008     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8009     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8010     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8012     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8014     doc.SketchManager.InsertSketch True
8015     Set feature = NewestFeature()
8016     Remember "0", feature
8017     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8018     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8020     doc.ClearSelection2 True
8021     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8022     Remember "1", feature
8023     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8024     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8026     doc.ClearSelection2 True
8027     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8028     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8029     Remember "2", feature
8030     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8033     doc.ClearSelection2 True
8034     p = Array(0.05#, 0.06#, 0.022#)
8035     p(2) = FlangeTop(p(2), 2, 1)
8036     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8037     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8046     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8049     doc.ClearSelection2 True
8050     StartSketch "XY", Nothing, 0.0#
8051     p = LocalPoint(0.0#, 0.0#, 0.0#)
8052     q = LocalPoint(0.1#, 0.06#, 0.0#)
8053     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8054     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8056     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8057     EndEntity
8058     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8059     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8060     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8062     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8064     doc.SketchManager.InsertSketch True
8065     Set feature = NewestFeature()
8066     Remember "0", feature
8067     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8070     doc.ClearSelection2 True
8071     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8072     Remember "1", feature
8073     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8076     doc.ClearSelection2 True
8077     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8078     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8079     Set flangeEdges(0) = segment
8080     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
8081     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8082     Set flangeEdges(1) = segment
8083     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
8084     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8085     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8086     Remember "2", feature
8087     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8090     doc.ClearSelection2 True
8091     Set feature = FoldedFlatPattern()
8092     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8101     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8104     doc.ClearSelection2 True
8105     StartSketch "XY", Nothing, 0.0#
8106     p = LocalPoint(0.0#, 0.0#, 0.0#)
8107     q = LocalPoint(0.1#, 0.06#, 0.0#)
8108     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8109     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8111     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8112     EndEntity
8113     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8114     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8115     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8117     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8119     doc.SketchManager.InsertSketch True
8120     Set feature = NewestFeature()
8121     Remember "0", feature
8122     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8125     doc.ClearSelection2 True
8126     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8127     Remember "1", feature
8128     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8131     doc.ClearSelection2 True
8132     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8133     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8134     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8143     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8146     doc.ClearSelection2 True
8147     StartSketch "XY", Nothing, 0.0#
8148     p = LocalPoint(0.0#, 0.0#, 0.0#)
8149     q = LocalPoint(0.1#, 0.06#, 0.0#)
8150     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8151     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8153     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8154     EndEntity
8155     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8156     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8157     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8159     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8161     doc.SketchManager.InsertSketch True
8162     Set feature = NewestFeature()
8163     Remember "0", feature
8164     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8167     doc.ClearSelection2 True
8168     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8169     Remember "1", feature
8170     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8173     doc.ClearSelection2 True
8174     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8175     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8176     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8185     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8188     doc.ClearSelection2 True
8189     StartSketch "XY", Nothing, 0.0#
8190     p = LocalPoint(0.0#, 0.0#, 0.0#)
8191     q = LocalPoint(0.1#, 0.06#, 0.0#)
8192     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8193     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8195     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8196     EndEntity
8197     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8198     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8199     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8201     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8203     doc.SketchManager.InsertSketch True
8204     Set feature = NewestFeature()
8205     Remember "0", feature
8206     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8207     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8209     doc.ClearSelection2 True
8210     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8211     Remember "1", feature
8212     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8215     doc.ClearSelection2 True
8216     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8217     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8218     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8227     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8230     doc.ClearSelection2 True
8231     StartSketch "XY", Nothing, 0.0#
8232     p = LocalPoint(0.0#, 0.0#, 0.0#)
8233     q = LocalPoint(0.1#, 0.06#, 0.0#)
8234     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8235     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8237     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8238     EndEntity
8239     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8240     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8241     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8243     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8245     doc.SketchManager.InsertSketch True
8246     Set feature = NewestFeature()
8247     Remember "0", feature
8248     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8251     doc.ClearSelection2 True
8252     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8253     Remember "1", feature
8254     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8257     doc.ClearSelection2 True
8258     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8259     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8260     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8268     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8271     doc.ClearSelection2 True
8272     StartSketch "XY", Nothing, 0.0#
8273     p = LocalPoint(0.0#, 0.0#, 0.0#)
8274     q = LocalPoint(0.1#, 0.06#, 0.0#)
8275     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8276     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8278     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8279     EndEntity
8280     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8281     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8282     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8284     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8286     doc.SketchManager.InsertSketch True
8287     Set feature = NewestFeature()
8288     Remember "0", feature
8289     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8292     doc.ClearSelection2 True
8293     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8294     Remember "1", feature
8295     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8298     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8300     doc.ClearSelection2 True
8301     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8302     Set feature = BreakCornerFeature(0.003#)
8303     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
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
8338     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8339     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8341     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8343     doc.ClearSelection2 True
8344     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8345     Set feature = BreakCornerFeature(0.005#)
8346     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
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
8381     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8384     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8386     doc.ClearSelection2 True
8387     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8388     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8389     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8390     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8391     Set feature = BreakCornerFeature(0.003#)
8392     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8401     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8404     doc.ClearSelection2 True
8405     StartSketch "XY", Nothing, 0.0#
8406     p = LocalPoint(0.0#, 0.0#, 0.0#)
8407     q = LocalPoint(0.1#, 0.06#, 0.0#)
8408     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8409     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8411     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8412     EndEntity
8413     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8414     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8415     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8417     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8419     doc.SketchManager.InsertSketch True
8420     Set feature = NewestFeature()
8421     Remember "0", feature
8422     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8425     doc.ClearSelection2 True
8426     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8427     Remember "1", feature
8428     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8431     doc.ClearSelection2 True
8432     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8433     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8435     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8436     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
8474     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8477     doc.ClearSelection2 True
8478     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8479     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8481     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8482     Remember "hole", feature
8483     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8484     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8486     doc.ClearSelection2 True
8487     Set axis1 = WorldAxis(1, 0, 0)
8488     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8490     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8492     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8494     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8495     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8497     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8499     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8500     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8511     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8512     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8514     doc.ClearSelection2 True
8515     StartSketch "XY", Nothing, 0.0#
8516     p = LocalPoint(0.0#, 0.0#, 0.0#)
8517     q = LocalPoint(0.1#, 0.06#, 0.0#)
8518     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8519     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8521     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8522     EndEntity
8523     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8524     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8525     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8527     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8529     doc.SketchManager.InsertSketch True
8530     Set feature = NewestFeature()
8531     Remember "0", feature
8532     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8535     doc.ClearSelection2 True
8536     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8537     Remember "1", feature
8538     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8539     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8541     doc.ClearSelection2 True
8542     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8543     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8545     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8546     Remember "hole", feature
8547     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8548     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8550     doc.ClearSelection2 True
8551     Set axis1 = WorldAxis(1, 0, 0)
8552     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8554     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8556     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8558     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8559     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8561     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8563     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8564     Remember "pattern", feature
8565     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8568     doc.ClearSelection2 True
8569     Set feature = ReferencePlane("YZ", 0.05#)
8570     Remember "4", feature
8571     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8574     doc.ClearSelection2 True
8575     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8577     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8579     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8580     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8582     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8583     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8585     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8587     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8588     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8599     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8600     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8602     doc.ClearSelection2 True
8603     StartSketch "XY", Nothing, 0.0#
8604     p = LocalPoint(0.0#, 0.0#, 0.0#)
8605     q = LocalPoint(0.1#, 0.06#, 0.0#)
8606     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8607     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8609     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8610     EndEntity
8611     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8612     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8613     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8615     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8617     doc.SketchManager.InsertSketch True
8618     Set feature = NewestFeature()
8619     Remember "0", feature
8620     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8623     doc.ClearSelection2 True
8624     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8625     Remember "1", feature
8626     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8629     doc.ClearSelection2 True
8630     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8631     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8633     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8634     Remember "hole", feature
8635     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8638     doc.ClearSelection2 True
8639     Set axis1 = WorldAxis(1, 0, 0)
8640     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8642     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8644     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8646     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8647     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8649     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8651     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8652     Remember "pattern", feature
8653     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8656     doc.ClearSelection2 True
8657     Set feature = ReferencePlane("YZ", 0.05#)
8658     Remember "4", feature
8659     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8662     doc.ClearSelection2 True
8663     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8665     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8667     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8668     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8670     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8671     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8673     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8675     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8676     Remember "5", feature
8677     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8678     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8680     doc.ClearSelection2 True
8681     Set feature = FoldedFlatPattern()
8682     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8688     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8691     doc.ClearSelection2 True
8692     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8693     Set feature = InsertComponent("P01a", "block", transform, True)
8694     Remember "0", feature
8695     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8698     doc.ClearSelection2 True
8699     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8700     Set feature = InsertComponent("P02a", "ring", transform, False)
8701     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
8707     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8710     doc.ClearSelection2 True
8711     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8712     Set feature = InsertComponent("P01a", "block", transform, True)
8713     Remember "0", feature
8714     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8717     doc.ClearSelection2 True
8718     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8719     Set feature = InsertComponent("P02a", "ring", transform, False)
8720     Remember "1", feature
8721     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8724     doc.ClearSelection2 True
8725     Set feature = components("block")
8726     Ground feature, False
8727     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8733     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8734     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8736     doc.ClearSelection2 True
8737     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8738     Set feature = InsertComponent("P01a", "block", transform, True)
8739     Remember "0", feature
8740     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8743     doc.ClearSelection2 True
8744     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8745     Set feature = InsertComponent("P02a", "ring", transform, False)
8746     Remember "1", feature
8747     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8750     doc.ClearSelection2 True
8751     Set feature = components("ring")
8752     Ground feature, True
8753     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8759     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8762     doc.ClearSelection2 True
8763     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8764     Set feature = InsertComponent("P01a", "block", transform, True)
8765     Remember "0", feature
8766     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8769     doc.ClearSelection2 True
8770     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8771     Set feature = InsertComponent("P02a", "ring", transform, False)
8772     Remember "1", feature
8773     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8776     doc.ClearSelection2 True
8777     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8779     feature.Visible = 0
8780     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8786     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8789     doc.ClearSelection2 True
8790     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8791     Set feature = InsertComponent("P01a", "block", transform, True)
8792     Remember "0", feature
8793     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8796     doc.ClearSelection2 True
8797     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8798     Set feature = InsertComponent("P02a", "ring", transform, False)
8799     Remember "1", feature
8800     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8803     doc.ClearSelection2 True
8804     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
8806     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
8807     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
8813     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8816     doc.ClearSelection2 True
8817     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8818     Set feature = InsertComponent("P01a", "block", transform, True)
8819     Remember "0", feature
8820     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8823     doc.ClearSelection2 True
8824     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8825     Set feature = InsertComponent("P02a", "ring", transform, False)
8826     Remember "1", feature
8827     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8830     doc.ClearSelection2 True
8831     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8833     doc.ClearSelection2 True
8834     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8835     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8836     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8837     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
8843     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8846     doc.ClearSelection2 True
8847     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8848     Set feature = InsertComponent("P01a", "block", transform, True)
8849     Remember "0", feature
8850     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8853     doc.ClearSelection2 True
8854     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8855     Set feature = InsertComponent("P02a", "ring", transform, False)
8856     Remember "1", feature
8857     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8860     doc.ClearSelection2 True
8861     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8863     doc.ClearSelection2 True
8864     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8865     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8866     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8867     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
8873     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8876     doc.ClearSelection2 True
8877     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8878     Set feature = InsertComponent("P01a", "block", transform, True)
8879     Remember "0", feature
8880     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8881     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8883     doc.ClearSelection2 True
8884     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8885     Set feature = InsertComponent("P02a", "ring", transform, False)
8886     Remember "1", feature
8887     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8890     doc.ClearSelection2 True
8891     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8893     doc.ClearSelection2 True
8894     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8895     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8896     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8897     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
8903     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8906     doc.ClearSelection2 True
8907     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8908     Set feature = InsertComponent("P01a", "block", transform, True)
8909     Remember "0", feature
8910     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8913     doc.ClearSelection2 True
8914     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8915     Set feature = InsertComponent("P02a", "ring", transform, False)
8916     Remember "1", feature
8917     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8918     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8920     doc.ClearSelection2 True
8921     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8923     doc.ClearSelection2 True
8924     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8925     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8926     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8927     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
8933     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8936     doc.ClearSelection2 True
8937     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8938     Set feature = InsertComponent("P01a", "block", transform, True)
8939     Remember "0", feature
8940     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8943     doc.ClearSelection2 True
8944     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8945     Set feature = InsertComponent("P02a", "ring", transform, False)
8946     Remember "1", feature
8947     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8950     doc.ClearSelection2 True
8951     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8953     doc.ClearSelection2 True
8954     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8955     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8956     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
8957     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
8963     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8966     doc.ClearSelection2 True
8967     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8968     Set feature = InsertComponent("P01a", "block", transform, True)
8969     Remember "0", feature
8970     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8973     doc.ClearSelection2 True
8974     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8975     Set feature = InsertComponent("P02a", "ring", transform, False)
8976     Remember "1", feature
8977     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8978     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8980     doc.ClearSelection2 True
8981     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8983     doc.ClearSelection2 True
8984     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8985     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8986     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
8987     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
8993     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8996     doc.ClearSelection2 True
8997     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8998     Set feature = InsertComponent("P03a", "P03a", transform, True)
8999     Remember "0", feature
9000     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9003     doc.ClearSelection2 True
9004     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9005     Set feature = InsertComponent("P16a", "P16a", transform, False)
9006     Remember "1", feature
9007     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9010     doc.ClearSelection2 True
9011     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9013     doc.ClearSelection2 True
9014     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9015     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9016     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9017     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9019     doc.ClearSelection2 True
9020     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9021     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9022     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9023     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9029     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9030     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9032     doc.ClearSelection2 True
9033     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9034     Set feature = InsertComponent("P03a", "P03a", transform, True)
9035     Remember "0", feature
9036     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9039     doc.ClearSelection2 True
9040     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9041     Set feature = InsertComponent("P16a", "P16a", transform, False)
9042     Remember "1", feature
9043     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9046     doc.ClearSelection2 True
9047     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9049     doc.ClearSelection2 True
9050     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9051     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9052     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9053     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9055     doc.ClearSelection2 True
9056     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9057     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9058     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9059     Remember "2", feature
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
9071     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9074     doc.ClearSelection2 True
9075     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9076     Set feature = InsertComponent("P01a", "P01a", transform, True)
9077     Remember "0", feature
9078     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9081     doc.ClearSelection2 True
9082     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9083     Set feature = InsertComponent("P16a", "P16a", transform, False)
9084     Remember "1", feature
9085     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9086     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9088     doc.ClearSelection2 True
9089     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9090     tangentTry = 0
9091     tangentAlign = 1
9092     tangentLog = ""
9093     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9095         doc.ClearSelection2 True
9096         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9097         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9098         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9099         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9100         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9101         If tangentOk Then Exit Do
9102         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9103         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9105         doc.EditUndo2 1
9106         tangentAlign = 1 - tangentAlign
9107         tangentTry = tangentTry + 1
    Loop
9109     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9110     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9111     Remember "2", feature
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
9123     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9126     doc.ClearSelection2 True
9127     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9128     Set feature = InsertComponent("P01a", "P01a", transform, True)
9129     Remember "0", feature
9130     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9133     doc.ClearSelection2 True
9134     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9135     Set feature = InsertComponent("P16a", "P16a", transform, False)
9136     Remember "1", feature
9137     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9138     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9140     doc.ClearSelection2 True
9141     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9142     tangentTry = 0
9143     tangentAlign = 0
9144     tangentLog = ""
9145     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9147         doc.ClearSelection2 True
9148         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9149         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9150         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9151         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9152         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9153         If tangentOk Then Exit Do
9154         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9155         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9157         doc.EditUndo2 1
9158         tangentAlign = 1 - tangentAlign
9159         tangentTry = tangentTry + 1
    Loop
9161     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9162     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9163     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9172     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9175     doc.ClearSelection2 True
9176     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9177     Set feature = InsertComponent("P01a", "block", transform, True)
9178     Remember "0", feature
9179     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9182     doc.ClearSelection2 True
9183     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9184     Set feature = InsertComponent("P02a", "ring", transform, False)
9185     Remember "1", feature
9186     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9187     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9189     doc.ClearSelection2 True
9190     Set axis1 = WorldAxis(1, 0, 0)
9191     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9193     doc.ClearSelection2 True
9194     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9196     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9198     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9200     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9202     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9204     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9206     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9207     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9216     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9219     doc.ClearSelection2 True
9220     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9221     Set feature = InsertComponent("P01a", "block", transform, True)
9222     Remember "0", feature
9223     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9226     doc.ClearSelection2 True
9227     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9228     Set feature = InsertComponent("P02a", "ring", transform, False)
9229     Remember "1", feature
9230     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9233     doc.ClearSelection2 True
9234     Set axis1 = WorldAxis(1, 0, 0)
9235     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9237     doc.ClearSelection2 True
9238     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9240     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9242     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9244     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9246     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9248     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9250     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9251     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
9257     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9260     doc.ClearSelection2 True
9261     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9262     Set feature = InsertComponent("P01a", "block", transform, True)
9263     Remember "0", feature
9264     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9267     doc.ClearSelection2 True
9268     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9269     Set feature = InsertComponent("P02a", "ring", transform, False)
9270     Remember "1", feature
9271     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9274     doc.ClearSelection2 True
9275     AddConfigurationState "second", Array("ring"), "master"
9276     Set feature = lastFeature
9277     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9283     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9286     doc.ClearSelection2 True
9287     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9288     Set feature = InsertComponent("P01a", "block", transform, True)
9289     Remember "0", feature
9290     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9293     doc.ClearSelection2 True
9294     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9295     Set feature = InsertComponent("P02a", "ring", transform, False)
9296     Remember "1", feature
9297     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9300     doc.ClearSelection2 True
9301     AddConfigurationState "second", Array("ring"), "second"
9302     Set feature = lastFeature
9303     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
9309     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9312     doc.ClearSelection2 True
9313     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9314     Set feature = InsertComponent("P01a", "block", transform, True)
9315     Remember "0", feature
9316     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9319     doc.ClearSelection2 True
9320     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9321     Set feature = InsertComponent("P02a", "ring", transform, False)
9322     Remember "1", feature
9323     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9326     doc.ClearSelection2 True
9327     AddDisplayStateState "View1", Array("ring"), "Default"
9328     Set feature = lastFeature
9329     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9335     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9338     doc.ClearSelection2 True
9339     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9340     Set feature = InsertComponent("P01a", "block", transform, True)
9341     Remember "0", feature
9342     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9345     doc.ClearSelection2 True
9346     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9347     Set feature = InsertComponent("P02a", "ring", transform, False)
9348     Remember "1", feature
9349     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9352     doc.ClearSelection2 True
9353     AddDisplayStateState "View1", Array("ring"), "View1"
9354     Set feature = lastFeature
9355     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9362     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9363     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9365     doc.ClearSelection2 True
9366     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9367     Set feature = InsertComponent("P01a", "block", transform, True)
9368     Remember "0", feature
9369     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9370     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9372     doc.ClearSelection2 True
9373     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9374     Set feature = InsertComponent("P02a", "ring", transform, False)
9375     Remember "1", feature
9376     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9379     doc.ClearSelection2 True
9380     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9382     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9384     doc.GraphicsRedraw2
9385     Set feature = lastFeature
9386     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9393     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9396     doc.ClearSelection2 True
9397     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9398     Set feature = InsertComponent("P01a", "block", transform, True)
9399     Remember "0", feature
9400     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9403     doc.ClearSelection2 True
9404     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9405     Set feature = InsertComponent("P02a", "ring", transform, False)
9406     Remember "1", feature
9407     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9410     doc.ClearSelection2 True
9411     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9413     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9415     doc.GraphicsRedraw2
9416     Set feature = lastFeature
9417     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9424     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9425     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9427     doc.ClearSelection2 True
9428     StartSketch "XZ", Nothing, 0.0#
9429     p = LocalPoint(0.0#, 0.0#, 0.0#)
9430     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9431     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9433     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9434     EndEntity
9435     Require segment, "Sketch entity creation failed"
9436     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9438     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9440     doc.SketchManager.InsertSketch True
9441     Set feature = NewestFeature()
9442     Remember "axis_circle", feature
9443     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9444     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9446     doc.ClearSelection2 True
9447     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9448     Remember "curve", feature
9449     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9452     doc.ClearSelection2 True
9453     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9454     Remember "profile_plane", feature
9455     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9456     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9458     doc.ClearSelection2 True
9459     StartSketchOnFeature Ref("profile_plane")
9460     p = LocalPoint(0.01#, 0.0#, 0.0#)
9461     ProfileCentre p
9462     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9463     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9465     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9466     EndEntity
9467     Require segment, "Sketch entity creation failed"
9468     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9469     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9471     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9473     doc.SketchManager.InsertSketch True
9474     Set feature = NewestFeature()
9475     Remember "profile", feature
9476     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9479     doc.ClearSelection2 True
9480     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9482     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9483     Set feature = Ref("curve")
9484     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9486     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9487     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9494     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9497     doc.ClearSelection2 True
9498     StartSketch "XZ", Nothing, 0.0#
9499     p = LocalPoint(0.0#, 0.0#, 0.0#)
9500     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9501     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9503     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9504     EndEntity
9505     Require segment, "Sketch entity creation failed"
9506     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9508     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9510     doc.SketchManager.InsertSketch True
9511     Set feature = NewestFeature()
9512     Remember "axis_circle", feature
9513     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9516     doc.ClearSelection2 True
9517     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9518     Remember "curve", feature
9519     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9522     doc.ClearSelection2 True
9523     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9524     Remember "profile_plane", feature
9525     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9528     doc.ClearSelection2 True
9529     StartSketchOnFeature Ref("profile_plane")
9530     p = LocalPoint(0.01#, 0.0#, 0.0#)
9531     ProfileCentre p
9532     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9533     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9535     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9536     EndEntity
9537     Require segment, "Sketch entity creation failed"
9538     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9539     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9541     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9543     doc.SketchManager.InsertSketch True
9544     Set feature = NewestFeature()
9545     Remember "profile", feature
9546     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9547     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9549     doc.ClearSelection2 True
9550     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9552     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9553     Set feature = Ref("curve")
9554     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9556     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9557     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9564     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9565     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9567     doc.ClearSelection2 True
9568     StartSketch "XZ", Nothing, 0.0#
9569     p = LocalPoint(0.0#, 0.0#, 0.0#)
9570     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9571     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9573     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9574     EndEntity
9575     Require segment, "Sketch entity creation failed"
9576     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9578     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9580     doc.SketchManager.InsertSketch True
9581     Set feature = NewestFeature()
9582     Remember "axis_circle", feature
9583     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9586     doc.ClearSelection2 True
9587     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9588     Remember "curve", feature
9589     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9592     doc.ClearSelection2 True
9593     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9594     Remember "profile_plane", feature
9595     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9598     doc.ClearSelection2 True
9599     StartSketchOnFeature Ref("profile_plane")
9600     p = LocalPoint(0.01#, 0.0#, 0.0#)
9601     ProfileCentre p
9602     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9603     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9605     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9606     EndEntity
9607     Require segment, "Sketch entity creation failed"
9608     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9609     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9611     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9613     doc.SketchManager.InsertSketch True
9614     Set feature = NewestFeature()
9615     Remember "profile", feature
9616     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9619     doc.ClearSelection2 True
9620     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9622     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9623     Set feature = Ref("curve")
9624     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9626     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9627     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9634     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9637     doc.ClearSelection2 True
9638     StartSketch "XZ", Nothing, 0.0#
9639     p = LocalPoint(0.0#, 0.0#, 0.0#)
9640     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9641     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9643     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9644     EndEntity
9645     Require segment, "Sketch entity creation failed"
9646     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9648     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9650     doc.SketchManager.InsertSketch True
9651     Set feature = NewestFeature()
9652     Remember "axis_circle", feature
9653     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9656     doc.ClearSelection2 True
9657     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9658     Remember "curve", feature
9659     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9662     doc.ClearSelection2 True
9663     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9664     Remember "profile_plane", feature
9665     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9668     doc.ClearSelection2 True
9669     StartSketchOnFeature Ref("profile_plane")
9670     p = LocalPoint(0.01#, 0.0#, 0.0#)
9671     ProfileCentre p
9672     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9673     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9675     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9676     EndEntity
9677     Require segment, "Sketch entity creation failed"
9678     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9679     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9681     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9683     doc.SketchManager.InsertSketch True
9684     Set feature = NewestFeature()
9685     Remember "profile", feature
9686     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9689     doc.ClearSelection2 True
9690     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9692     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9693     Set feature = Ref("curve")
9694     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9696     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9697     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9704     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9707     doc.ClearSelection2 True
9708     StartSketch "XZ", Nothing, 0.0#
9709     p = LocalPoint(0.0#, 0.0#, 0.0#)
9710     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9711     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9713     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9714     EndEntity
9715     Require segment, "Sketch entity creation failed"
9716     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9718     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9720     doc.SketchManager.InsertSketch True
9721     Set feature = NewestFeature()
9722     Remember "axis_circle", feature
9723     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9726     doc.ClearSelection2 True
9727     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9728     Remember "curve", feature
9729     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9732     doc.ClearSelection2 True
9733     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9734     Remember "profile_plane", feature
9735     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9738     doc.ClearSelection2 True
9739     StartSketchOnFeature Ref("profile_plane")
9740     p = LocalPoint(0.01#, 0.0#, 0.0#)
9741     ProfileCentre p
9742     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9743     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9745     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9746     EndEntity
9747     Require segment, "Sketch entity creation failed"
9748     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9749     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9751     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9753     doc.SketchManager.InsertSketch True
9754     Set feature = NewestFeature()
9755     Remember "profile", feature
9756     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9759     doc.ClearSelection2 True
9760     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9762     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9763     Set feature = Ref("curve")
9764     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9766     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9767     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9774     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9775     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9777     doc.ClearSelection2 True
9778     StartSketch "XZ", Nothing, 0.0#
9779     p = LocalPoint(0.0#, 0.0#, 0.0#)
9780     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9781     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9783     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9784     EndEntity
9785     Require segment, "Sketch entity creation failed"
9786     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9788     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9790     doc.SketchManager.InsertSketch True
9791     Set feature = NewestFeature()
9792     Remember "axis_circle", feature
9793     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9796     doc.ClearSelection2 True
9797     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9798     Remember "curve", feature
9799     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9802     doc.ClearSelection2 True
9803     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9804     Remember "profile_plane", feature
9805     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9808     doc.ClearSelection2 True
9809     StartSketchOnFeature Ref("profile_plane")
9810     p = LocalPoint(0.01#, 0.0#, 0.0#)
9811     ProfileCentre p
9812     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9813     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9815     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9816     EndEntity
9817     Require segment, "Sketch entity creation failed"
9818     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9819     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9821     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9823     doc.SketchManager.InsertSketch True
9824     Set feature = NewestFeature()
9825     Remember "profile", feature
9826     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9827     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9829     doc.ClearSelection2 True
9830     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9832     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9833     Set feature = Ref("curve")
9834     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9836     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9837     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9844     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9845     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9847     doc.ClearSelection2 True
9848     StartSketch "XZ", Nothing, 0.0#
9849     p = LocalPoint(0.0#, 0.0#, 0.0#)
9850     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9851     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9853     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9854     EndEntity
9855     Require segment, "Sketch entity creation failed"
9856     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9858     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9860     doc.SketchManager.InsertSketch True
9861     Set feature = NewestFeature()
9862     Remember "axis_circle", feature
9863     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
9864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9866     doc.ClearSelection2 True
9867     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9868     Remember "curve", feature
9869     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9872     doc.ClearSelection2 True
9873     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9874     Remember "profile_plane", feature
9875     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9876     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9878     doc.ClearSelection2 True
9879     StartSketchOnFeature Ref("profile_plane")
9880     p = LocalPoint(0.01#, 0.0#, 0.0#)
9881     ProfileCentre p
9882     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9883     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9885     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9886     EndEntity
9887     Require segment, "Sketch entity creation failed"
9888     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9889     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9891     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9893     doc.SketchManager.InsertSketch True
9894     Set feature = NewestFeature()
9895     Remember "profile", feature
9896     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9899     doc.ClearSelection2 True
9900     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9902     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9903     Set feature = Ref("curve")
9904     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9906     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9907     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9914     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9917     doc.ClearSelection2 True
9918     StartSketch "XZ", Nothing, 0.0#
9919     p = LocalPoint(0.0#, 0.0#, 0.0#)
9920     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9921     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9923     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9924     EndEntity
9925     Require segment, "Sketch entity creation failed"
9926     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9928     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9930     doc.SketchManager.InsertSketch True
9931     Set feature = NewestFeature()
9932     Remember "axis_circle", feature
9933     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9936     doc.ClearSelection2 True
9937     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
9938     Remember "curve", feature
9939     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9940     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9942     doc.ClearSelection2 True
9943     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9944     Remember "profile_plane", feature
9945     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9948     doc.ClearSelection2 True
9949     StartSketchOnFeature Ref("profile_plane")
9950     p = LocalPoint(0.01#, 0.0#, 0.0#)
9951     ProfileCentre p
9952     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9953     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9955     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9956     EndEntity
9957     Require segment, "Sketch entity creation failed"
9958     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9959     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9961     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9963     doc.SketchManager.InsertSketch True
9964     Set feature = NewestFeature()
9965     Remember "profile", feature
9966     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9967     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9969     doc.ClearSelection2 True
9970     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9972     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9973     Set feature = Ref("curve")
9974     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9976     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9977     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9986     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9989     doc.ClearSelection2 True
9990     StartSketch "XZ", Nothing, 0.0#
9991     p = LocalPoint(0.0#, 0.0#, 0.0#)
9992     q = LocalPoint(0.04#, 0.0#, 0.0#)
9993     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9994     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9996     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9997     EndEntity
9998     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10000     segment.ConstructionGeometry = False
10001     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10002     p = LocalPoint(0.04#, 0.0#, 0.0#)
10003     q = LocalPoint(0.04#, 0.0#, 0.005#)
10004     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10005     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10007     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10008     EndEntity
10009     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10011     segment.ConstructionGeometry = False
10012     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10013     p = LocalPoint(0.04#, 0.0#, 0.005#)
10014     q = LocalPoint(0.005#, 0.0#, 0.005#)
10015     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10016     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10018     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10019     EndEntity
10020     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10022     segment.ConstructionGeometry = False
10023     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10024     p = LocalPoint(0.005#, 0.0#, 0.005#)
10025     q = LocalPoint(0.005#, 0.0#, 0.03#)
10026     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10027     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10029     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10030     EndEntity
10031     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10033     segment.ConstructionGeometry = False
10034     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10035     p = LocalPoint(0.005#, 0.0#, 0.03#)
10036     q = LocalPoint(0.0#, 0.0#, 0.03#)
10037     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10038     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10040     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10041     EndEntity
10042     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10044     segment.ConstructionGeometry = False
10045     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10046     p = LocalPoint(0.0#, 0.0#, 0.03#)
10047     q = LocalPoint(0.0#, 0.0#, 0.0#)
10048     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10049     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10051     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10052     EndEntity
10053     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10055     segment.ConstructionGeometry = False
10056     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10058     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10060     doc.SketchManager.InsertSketch True
10061     Set feature = NewestFeature()
10062     Remember "0", feature
10063     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10066     doc.ClearSelection2 True
10067     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10069     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10071     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10072     Remember "1", feature
10073     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10076     doc.ClearSelection2 True
10077     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10078     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10080     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10081     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10086     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10089     doc.ClearSelection2 True
10090     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10091     Set feature = doc
10092     Remember "0", feature
End Sub
