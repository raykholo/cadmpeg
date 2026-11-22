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
2527     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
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
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2542     If reliefType = swCornerCircularRelief Then
2543         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2545         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2547         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2549         kept = cornerItem.SlotLength
    Else
2551         Exit Sub
    End If
2553     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2560     lengthMode = probeCandidate
2561     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2562     MultiEdgeLength = height
2563     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2564     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2565     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2575     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2577     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2579     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2580     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2582     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2584     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2585     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2589         RecordMitigation "corner-relief-body-scope", True, True
2590         bodyList = SolidBodies()
2591         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2592         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2594         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2596         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2597         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2598         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2599         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2601         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2602         If reliefError = swCornerReliefError_InvalidBody Then
2603             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2605             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2606             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2608             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2610         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2612     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2613     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2614     For index = LBound(corners) To UBound(corners)
2615         Set cornerItem = corners(index)
2616         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2618             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2620             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2622             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2627     For index = LBound(corners) To UBound(corners)
2628         Set cornerItem = corners(index)
2629         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2632     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2633     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2634     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2644     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2646     b = edge.GetEndVertex().GetPoint()
2647     length = PointDistance(a, b)
2648     If kind = "width" Then
2649         If PointDistance(corner, b) < 0.000000001 Then
2650             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2652             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2654         startAt = firstValue: endAt = firstValue + secondValue
    Else
2656         k = 0
2657         For i = 1 To 2
2658             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2660         If b(k) < a(k) Then
2661             swap = a: a = b: b = swap
        End If
2663         startAt = firstValue: endAt = length - secondValue
    End If
2665     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2666     For i = 0 To 2
2667         unit(i) = (b(i) - a(i)) / length
2668         startPoint(i) = a(i) + unit(i) * startAt
2669         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2671     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2678     first = LBound(matrix)
2679     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2680     length = Sqr(du * du + dv * dv)
2681     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2682     nu = -dv / length: nv = du / length
2683     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2684     If component * side < 0 Then
2685         nu = -nu: nv = -nv: component = -component
    End If
2687     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2688     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2699     candidate = probeCandidate
2700     If Len(candidate) = 0 Then candidate = "reverse-false"
2701     reverseSide = (Right$(candidate, 12) = "reverse-true")
2702     before = MeasuredExtreme(hemAxis, 1)
2703     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2704     target(0) = x: target(1) = y: target(2) = z
2705     If Left$(candidate, 15) = "edge-other-face" Then
2706         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2709     doc.ClearSelection2 True
2710     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2711     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2713     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2714     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2716     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2717     after = MeasuredExtreme(hemAxis, 1)
2718     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2719     added = volumeAfter - volumeBefore
2720     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2721     If added < 0.001 Then
2722         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2723         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2725     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2726     middle = before - thickness * 1000# / 2#
2727     delta = centroid - middle
2728     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2729     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2730     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2731     probeNote = noteText
2732     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2737     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2738     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2739         RecordMitigation "hem-edge-at-flange-top", False, True
2740         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2745     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2755     matrix = view.ModelToViewTransform.ArrayData
2756     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2757     first = LBound(matrix)
2758     For i = 0 To 5
2759         ones = 0
2760         zeros = 0
2761         For j = 0 To 2
2762             If i < 3 Then
2763                 value = CDbl(matrix(first + 3 * i + j))
            Else
2765                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2767             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2768             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2770         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2772     For i = 0 To 2
2773         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2780     first = LBound(matrix)
2781     For j = 0 To 2
2782         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2784     For i = 0 To 2
2785         For j = 0 To 2
2786             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2789     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2793     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2801     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2806     For i = 0 To 2
2807         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2809     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2815     stored = record(key)
2816     If convert = 0 Then
2817         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2819         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2830     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2832     matrix = view.ModelToViewTransform.ArrayData
2833     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2835     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2836     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2837     Set found = New Collection
2838     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2840         Set curve = entity.GetCurve()
2841         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2843             If curve.IsLine() Then
2844                 Set record = CreateObject("Scripting.Dictionary")
2845                 record("kind") = "line"
2846                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2848                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2850                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2852                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2855                 parameters = curve.CircleParams
2856                 Set record = CreateObject("Scripting.Dictionary")
2857                 record("kind") = "circle"
2858                 Set record("entity") = entity
2859                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2861                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2866     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2867     chosen = -1
2868     For convert = 0 To 1
2869         ok = True
2870         For Each record In found
2871             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2872             If record("kind") = "line" Then
2873                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2876         If ok Then
2877             chosen = convert
2878             Exit For
        End If
    Next convert
2881     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2882     spaceName = IIf(chosen = 0, "model", "view")
2883     For Each record In found
2884         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2885         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2887     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2893     For Each record In records
2894         If record("kind") = "line" Then
2895             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2896                 Set PlanSingle = record
2897                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2906     For Each record In records
2907         If record("kind") = "circle" Then
2908             If NearFlat(record("a"), point) Then
2909                 Set PlanReference = record
2910                 Exit Function
            End If
        End If
    Next record
2914     For Each record In records
2915         If record("kind") = "line" Then
2916             a = record("a")
2917             b = record("b")
2918             runX = b(0) - a(0)
2919             runY = b(1) - a(1)
2920             size = Sqr(runX * runX + runY * runY)
2921             If size > 0.000000001 Then
2922                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2923                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2924                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2925                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2926                         Set PlanReference = record
2927                         Exit Function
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
2939     dx = second(0) - first(0)
2940     dy = second(1) - first(1)
2941     length = Sqr(dx * dx + dy * dy)
2942     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2943     Set lineRecord = PlanSingle(records, first, second)
2944     If Not lineRecord Is Nothing Then
2945         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2947         DimensionPlan.Add lineRecord
2948         Exit Function
    End If
2950     Set one = PlanReference(records, first, dx / length, dy / length)
2951     Set two = PlanReference(records, second, dx / length, dy / length)
2952     If one Is Nothing Or two Is Nothing Then Exit Function
2953     If one Is two Then Exit Function
2954     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2956     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2958     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2962     On Error GoTo Failed
2963     Pick entity, appendSelection, 0
2964     TryPick = True
2965     Exit Function
Failed:
2967     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2974     doc.ClearSelection2 True
2975     If source Is Nothing Then
2976         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2978         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2981         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2983         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2985         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2987     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2991     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2992         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2994         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2996         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2998         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2999         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3001     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3007     For Each record In plan
3008         If Len(kinds) > 0 Then kinds = kinds & "+"
3009         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3012     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3014     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3016     doc.ClearSelection2 True
3017     Set pickView = view
3018     i = 0
3019     For Each record In plan
3020         If Not TryPick(record("entity"), i > 0) Then
3021             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3023             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3024             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3026         i = i + 1
    Next record
3028     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3030     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3032     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3034     Set display = doc.AddDimension2(textX, textY, 0#)
3035     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3037     Set dimensionValue = display.GetDimension2(0)
3038     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3040     measured = dimensionValue.SystemValue / 0.001
3041     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3043     doc.ClearSelection2 True
3044     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3050     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3052     Set view = drawingInterface.GetFirstView()
3053     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3055         Set display = view.GetFirstDisplayDimension5()
3056         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3058             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3059             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3061             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3063             If seen.Exists(key) Then
3064                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3067                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3070             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3073         Set view = view.GetNextView()
    Loop
3075     For i = LBound(expected) To UBound(expected)
3076         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3078         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3079         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3081             seen.Remove key
        Else
3083             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3087     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3088     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3099     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3101     Set sheetObject = drawingInterface.GetCurrentSheet()
3102     Require sheetObject, "The new drawing has no current sheet"
3103     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3105     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3106     labels = Array("base", "vertical", "beside")
3107     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3108     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3109     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3110     For k = 0 To 2
3111         Set activeView = views(k)
3112         axes(k) = ViewDrop(activeView)
3113         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3115         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3117     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3118     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3119     ReDim expected(UBound(dims))
3120     For index = 0 To UBound(dims)
3121         dimensionItem = dims(index)
3122         expected(index) = CDbl(dimensionItem(0))
3123         chosenView = -1
3124         For k = 0 To 2
3125             If Not cacheDone(k) Then
3126                 Set activeView = views(k)
3127                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3128                 cacheDone(k) = True
            End If
3130             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3131             If Not plan Is Nothing Then
3132                 chosenView = k
3133                 Exit For
            End If
        Next k
3136         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3137         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3139         outline = activeView.GetOutline()
3140         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3141         text = ""
    stepLabel = currentIdentity & ": Count"
3143         For k = 0 To plan.Count - 1
3144             If k > 0 Then text = text & " + "
3145             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3148         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3150     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3157     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3159     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3160     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3162     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3163     If Err.Number = 0 Then SaveFile path
3164     failureNumber = Err.Number
3165     failure = Err.Description
3166     failingStep = stepLabel
3167     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3169     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3170     stepLabel = failingStep
3171     On Error GoTo 0
3172     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3173     stepLabel = currentIdentity & ": DXF file check"
3174     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3176     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3178     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3180     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3185     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3186     Set BreakCornerFeature = NewestFeature()
3187     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3189     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3195     Set FoldedFlatPattern = FindFeature("FlatPattern")
3196     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3198     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3199     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3200     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3212     along = distance: across = distance * Tan(angle)
3213     If wantFlipped Then
3214         wanted = across: other = along
    Else
3216         wanted = along: other = across
    End If
3218     flipBit = wantFlipped
3219     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3221         doc.ClearSelection2 True
3222         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3223         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3225         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3226         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3227         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3229         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3230         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3231         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3232         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3233         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3235         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3237         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3239         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3240         flipBit = Not flipBit
    Next attempt
3242     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3243     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3250     RecordMitigation "fillet3-variable-doc-example", True, True
3251     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3253     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3255         doc.ClearSelection2 True
3256         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3259     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3260     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3271     RecordMitigation "fillet-variable-featuredata", True, True
3272     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3273     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3274     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3276     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3278     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3279     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3281     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3282     Set edgeArray(0) = edge
3283     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3285     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3287     count = filletData.FilletItemsCount
3288     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3290         RecordMitigation "fillet-variable-access-selections", True, True
3291         firstCount = count
3292         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3293         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3295         accessed = filletData.AccessSelections(doc, Nothing)
3296         failureNumber = Err.Number
3297         failure = Err.Description
3298         Err.Clear
3299         On Error GoTo 0
3300         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3304             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3305             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3307         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3309         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3311         count = filletData.FilletItemsCount
3312         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3314             If accessed Then filletData.ReleaseSelectionAccess
3315             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3317         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3320     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3322     Set ends(1) = edge.GetEndVertex()
3323     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3325         Set filletItem = filletData.GetFilletItemAtIndex(index)
3326         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3327         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3329         point = filletItem.GetPoint()
3330         failure = Err.Description
3331         If Err.Number <> 0 Then point = Empty
3332         Err.Clear
3333         On Error GoTo 0
3334         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3335         matched = -1
3336         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3338             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3340         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3341         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3342         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3344         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3347     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3349     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3350     If VariableFilletFeatureData Is Nothing Then
3351         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3353         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
3358     If value Then
3359         YesNo = "True"
    Else
3361         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3370     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3372     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3374     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3375     If selected Or after = before + 1 Then
3376         If Not selected Then
3377             RecordMitigation "feature-select2-false-but-selected", True, True
3378             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3380         Exit Sub
    End If
3382     If Len(byNameType) > 0 Then
3383         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3385         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3387         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3388             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3389             Exit Sub
        End If
    End If
3392     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Sub SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3398     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3399     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3401         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3403         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3405         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3406         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3407         If grew = 1 Then
3408             If i > 0 Then
3409                 RecordMitigation "start-point-select-type", True, True
3410                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3412             Exit Sub
        End If
    Next i
3415     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Sub

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3421     If candidate Is Nothing Then
3422         Set made = NewestFeature()
    Else
3424         Set made = candidate
    End If
3426     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3428     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3430     shown = made.Name
3431     For Each piece In Split(LCase$(wanted), "|")
3432         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3434     If shown = beforeName Or Not found Then
3435         stepLabel = currentIdentity & ": " & apiName
3436         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3438     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3443     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3445     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3449     If returned Then Exit Sub
3450     RecordMitigation "variable-helix-call-returned-false", False, True
3451     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3459     Set helixData = helix.GetDefinition()
3460     If helixData Is Nothing Then
3461         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3462         Exit Sub
    End If
3464     pitchCount = "n/a"
3465     If wantVariable Then
3466         pitchCount = "unreadable"
3467         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3469         pitchCount = CStr(helixData.PitchCount)
3470         If Err.Number <> 0 Then pitchCount = "unreadable"
3471         Err.Clear
3472         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3475     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3477     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3482     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3483     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3485         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3487     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3489         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3491     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3493         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3495     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3496     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3503     doc.ClearSelection2 True
3504     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3505     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3507     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3508     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3509     HelixReadBack made, expected, label, False
3510     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Defined by pitch and revolution; every later
    ' region's Height argument carries its cumulative revolutions.
    Dim beforeName As String, candidate As Object, made As Object, i As Long
    stepLabel = currentIdentity & ": ClearSelection2"
3518     doc.ClearSelection2 True
3519     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3520     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3522     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, swHelixDefinedBy_PitchAndRevolution, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3524     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3525     For i = 1 To (UBound(regions) + 1) \ 3 - 1
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3527         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(regions(3 * i), regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3530     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3531     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3532     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3533     Set BuildVariableHelix = made
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve (mark 0) and coincident with its start point (mark 1).
    Dim beforeName As String, made As Object, summary As String
    stepLabel = currentIdentity & ": ClearSelection2"
3540     doc.ClearSelection2 True
3541     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3542     SelectStartPoint x, y, z
3543     summary = SelectionSummary()
3544     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3546     Set made = doc.FeatureManager.InsertRefPlane(swRefPlaneReferenceConstraint_Perpendicular, 0#, swRefPlaneReferenceConstraint_Coincident, 0#, 0, 0#)
3547     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3548     Set PlaneNormalToCurve = made
End Function

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3554     doc.ClearSelection2 True
3555     sketchPlane = "on_plane"
3556     Require planeFeature, "Profile plane was not built"
3557     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3559     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3561     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3566     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3567     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3568     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3575     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3577     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3579     Set centrePoint = circleSegment.GetCenterPoint2()
3580     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3582     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3584     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3586     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3588     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3590     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3591     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3593     doc.SketchAddConstraints "sgATPIERCE"
3594     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3595     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3597     doc.ClearSelection2 True
3598     Exit Sub
Skipped:
3600     reason = Err.Description
3601     On Error Resume Next
3602     RecordMitigation "pierce-relation-skipped", True, True
3603     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3604     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3606     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3610     Select Case index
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
3722     Select Case index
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
3834     Select Case index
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
3846     Select Case index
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
3958     checkFailures = ""
3959     checkReport = ""
3960     Select Case index
        Case 0
3962             ExpectVolume 6000.0#
3963             ExpectBound 0, -1, -10.0#
3964             ExpectBound 1, -1, -15.0#
3965             ExpectBound 2, -1, 0.0#
3966             ExpectBound 0, 1, 10.0#
3967             ExpectBound 1, 1, 15.0#
3968             ExpectBound 2, 1, 10.0#
        Case 1
3970             ExpectVolume 7200.0#
3971             ExpectBound 0, -1, -10.0#
3972             ExpectBound 1, -1, -15.0#
3973             ExpectBound 2, -1, 0.0#
3974             ExpectBound 0, 1, 10.0#
3975             ExpectBound 1, 1, 15.0#
3976             ExpectBound 2, 1, 12.0#
        Case 2
3978             ExpectVolume 62831.85#
3979             ExpectBound 0, -1, -30.0#
3980             ExpectBound 1, -1, -30.0#
3981             ExpectBound 2, -1, 0.0#
3982             ExpectBound 0, 1, 30.0#
3983             ExpectBound 1, 1, 30.0#
3984             ExpectBound 2, 1, 40.0#
        Case 3
3986             ExpectVolume 47123.89#
3987             ExpectBound 2, -1, 0.0#
3988             ExpectBound 2, 1, 40.0#
        Case 4
3990             ExpectVolume 5803.65#
3991             ExpectBound 0, -1, -10.0#
3992             ExpectBound 1, -1, -15.0#
3993             ExpectBound 2, -1, 0.0#
3994             ExpectBound 0, 1, 10.0#
3995             ExpectBound 1, 1, 15.0#
3996             ExpectBound 2, 1, 10.0#
        Case 5
3998             ExpectVolume 5671.7#
3999             ExpectBound 0, -1, -10.0#
4000             ExpectBound 1, -1, -15.0#
4001             ExpectBound 2, -1, 0.0#
4002             ExpectBound 0, 1, 10.0#
4003             ExpectBound 1, 1, 15.0#
4004             ExpectBound 2, 1, 10.0#
        Case 6
4006             ExpectVolume 5991.42#
4007             ExpectBound 0, -1, -10.0#
4008             ExpectBound 1, -1, -15.0#
4009             ExpectBound 2, -1, 0.0#
4010             ExpectBound 0, 1, 10.0#
4011             ExpectBound 1, 1, 15.0#
4012             ExpectBound 2, 1, 10.0#
        Case 7
4014             ExpectVolume 5980.69#
4015             ExpectBound 0, -1, -10.0#
4016             ExpectBound 1, -1, -15.0#
4017             ExpectBound 2, -1, 0.0#
4018             ExpectBound 0, 1, 10.0#
4019             ExpectBound 1, 1, 15.0#
4020             ExpectBound 2, 1, 10.0#
        Case 8
4022             ExpectVolume 5982.83#
4023             ExpectBound 0, -1, -10.0#
4024             ExpectBound 1, -1, -15.0#
4025             ExpectBound 2, -1, 0.0#
4026             ExpectBound 0, 1, 10.0#
4027             ExpectBound 1, 1, 15.0#
4028             ExpectBound 2, 1, 10.0#
        Case 9
4030             ExpectBound 0, -1, -10.0#
4031             ExpectBound 1, -1, -15.0#
4032             ExpectBound 2, -1, 0.0#
4033             ExpectBound 0, 1, 10.0#
4034             ExpectBound 1, 1, 15.0#
4035             ExpectBound 2, 1, 10.0#
        Case 10
4037             ExpectBound 0, -1, -10.0#
4038             ExpectBound 1, -1, -15.0#
4039             ExpectBound 2, -1, 0.0#
4040             ExpectBound 0, 1, 10.0#
4041             ExpectBound 1, 1, 15.0#
4042             ExpectBound 2, 1, 10.0#
        Case 11
4044             ExpectVolume 5990.0#
4045             ExpectBound 0, -1, -10.0#
4046             ExpectBound 1, -1, -15.0#
4047             ExpectBound 2, -1, 0.0#
4048             ExpectBound 0, 1, 10.0#
4049             ExpectBound 1, 1, 15.0#
4050             ExpectBound 2, 1, 10.0#
        Case 12
4052             ExpectVolume 5977.5#
4053             ExpectBound 0, -1, -10.0#
4054             ExpectBound 1, -1, -15.0#
4055             ExpectBound 2, -1, 0.0#
4056             ExpectBound 0, 1, 10.0#
4057             ExpectBound 1, 1, 15.0#
4058             ExpectBound 2, 1, 10.0#
        Case 13
4060             ExpectVolume 5980.0#
4061             ExpectBound 0, -1, -10.0#
4062             ExpectBound 1, -1, -15.0#
4063             ExpectBound 2, -1, 0.0#
4064             ExpectBound 0, 1, 10.0#
4065             ExpectBound 1, 1, 15.0#
4066             ExpectBound 2, 1, 10.0#
        Case 14
4068             ExpectVolume 5980.0#
4069             ExpectBound 0, -1, -10.0#
4070             ExpectBound 1, -1, -15.0#
4071             ExpectBound 2, -1, 0.0#
4072             ExpectBound 0, 1, 10.0#
4073             ExpectBound 1, 1, 15.0#
4074             ExpectBound 2, 1, 10.0#
        Case 15
4076             ExpectVolume 5976.91#
4077             ExpectBound 0, -1, -10.0#
4078             ExpectBound 1, -1, -15.0#
4079             ExpectBound 2, -1, 0.0#
4080             ExpectBound 0, 1, 10.0#
4081             ExpectBound 1, 1, 15.0#
4082             ExpectBound 2, 1, 10.0#
        Case 16
4084             ExpectVolume 5976.91#
4085             ExpectBound 0, -1, -10.0#
4086             ExpectBound 1, -1, -15.0#
4087             ExpectBound 2, -1, 0.0#
4088             ExpectBound 0, 1, 10.0#
4089             ExpectBound 1, 1, 15.0#
4090             ExpectBound 2, 1, 10.0#
        Case 17
4092             ExpectVolume 2098.5#
4093             ExpectBound 0, -1, -10.0#
4094             ExpectBound 1, -1, -15.0#
4095             ExpectBound 2, -1, 0.0#
4096             ExpectBound 0, 1, 10.0#
4097             ExpectBound 1, 1, 15.0#
4098             ExpectBound 2, 1, 10.0#
        Case 18
4100             ExpectVolume 2672.0#
4101             ExpectBound 0, -1, -10.0#
4102             ExpectBound 1, -1, -15.0#
4103             ExpectBound 2, -1, 0.0#
4104             ExpectBound 0, 1, 10.0#
4105             ExpectBound 1, 1, 15.0#
4106             ExpectBound 2, 1, 10.0#
        Case 19
4108             ExpectVolume 11623.01#
4109             ExpectBound 0, -1, 0.0#
4110             ExpectBound 1, -1, 0.0#
4111             ExpectBound 2, -1, 0.0#
4112             ExpectBound 0, 1, 60.0#
4113             ExpectBound 1, 1, 40.0#
4114             ExpectBound 2, 1, 5.0#
        Case 20
4116             ExpectVolume 11497.35#
4117             ExpectBound 0, -1, 0.0#
4118             ExpectBound 1, -1, 0.0#
4119             ExpectBound 2, -1, 0.0#
4120             ExpectBound 0, 1, 60.0#
4121             ExpectBound 1, 1, 40.0#
4122             ExpectBound 2, 1, 5.0#
        Case 21
4124             ExpectVolume 13288.94#
4125             ExpectBound 0, -1, -30.0#
4126             ExpectBound 1, -1, -30.0#
4127             ExpectBound 2, -1, 0.0#
4128             ExpectBound 0, 1, 30.0#
4129             ExpectBound 1, 1, 30.0#
4130             ExpectBound 2, 1, 5.0#
        Case 22
4132             ExpectVolume 13006.19#
4133             ExpectBound 0, -1, -30.0#
4134             ExpectBound 1, -1, -30.0#
4135             ExpectBound 2, -1, 0.0#
4136             ExpectBound 0, 1, 30.0#
4137             ExpectBound 1, 1, 30.0#
4138             ExpectBound 2, 1, 5.0#
        Case 23
4140             ExpectVolume 6250.0#
4141             ExpectBound 0, -1, -10.0#
4142             ExpectBound 1, -1, -20.0#
4143             ExpectBound 2, -1, 0.0#
4144             ExpectBound 0, 1, 10.0#
4145             ExpectBound 1, 1, 20.0#
4146             ExpectBound 2, 1, 10.0#
        Case 24
4148             ExpectVolume 6300.0#
4149             ExpectBound 0, -1, -10.0#
4150             ExpectBound 1, -1, -20.0#
4151             ExpectBound 2, -1, 0.0#
4152             ExpectBound 0, 1, 10.0#
4153             ExpectBound 1, 1, 20.0#
4154             ExpectBound 2, 1, 10.0#
        Case 25
4156             ExpectVolume 825.71#
        Case 26
4158             ExpectVolume 1290.17#
        Case 27
4160             ExpectBound 0, -1, -10.0#
4161             ExpectBound 1, -1, -10.0#
4162             ExpectBound 2, -1, 0.0#
4163             ExpectBound 0, 1, 10.0#
4164             ExpectBound 1, 1, 10.0#
4165             ExpectBound 2, 1, 30.0#
        Case 28
4167             ExpectBound 0, -1, -10.0#
4168             ExpectBound 1, -1, -10.0#
4169             ExpectBound 2, -1, 0.0#
4170             ExpectBound 0, 1, 10.0#
4171             ExpectBound 1, 1, 10.0#
4172             ExpectBound 2, 1, 40.0#
        Case 29
4174             ExpectVolume 6000.0#
4175             ExpectSize 0, 20.0#
4176             ExpectSize 1, 30.0#
4177             ExpectSize 2, 10.0#
        Case 30
4179             ExpectVolume 9375.0#
4180             ExpectSize 0, 25.0#
4181             ExpectSize 1, 30.0#
4182             ExpectSize 2, 12.5#
        Case 31
4184             ExpectVolume 392.7#
4185             ExpectBound 0, -1, -5.0#
4186             ExpectBound 1, -1, -5.0#
4187             ExpectBound 2, -1, 15.0#
4188             ExpectBound 0, 1, 5.0#
4189             ExpectBound 1, 1, 5.0#
4190             ExpectBound 2, 1, 20.0#
        Case 32
4192             ExpectVolume 392.7#
4193             ExpectBound 0, -1, -5.0#
4194             ExpectBound 1, -1, -5.0#
4195             ExpectBound 2, -1, 20.0#
4196             ExpectBound 0, 1, 5.0#
4197             ExpectBound 1, 1, 5.0#
4198             ExpectBound 2, 1, 25.0#
        Case 33
4200             ExpectVolume 299.43#
        Case 34
4202             ExpectVolume 318.09#
        Case 35
4204             ExpectVolume 6000.0#
4205             ExpectBound 0, -1, -10.0#
4206             ExpectBound 1, -1, -15.0#
4207             ExpectBound 2, -1, 0.0#
4208             ExpectBound 0, 1, 10.0#
4209             ExpectBound 1, 1, 15.0#
4210             ExpectBound 2, 1, 10.0#
        Case 36
4212             ExpectVolume 6000.0#
4213             ExpectBound 0, -1, -10.0#
4214             ExpectBound 1, -1, -15.0#
4215             ExpectBound 2, -1, 0.0#
4216             ExpectBound 0, 1, 10.0#
4217             ExpectBound 1, 1, 15.0#
4218             ExpectBound 2, 1, 10.0#
        Case 37
4220             ExpectVolume 392.7#
4221             ExpectSize 0, 5.0#
4222             ExpectSize 1, 5.0#
4223             ExpectSize 2, 20.0#
        Case 38
4225             ExpectVolume 12000.0#
4226             ExpectBound 0, -1, 0.0#
4227             ExpectBound 1, -1, 0.0#
4228             ExpectBound 2, -1, 0.0#
4229             ExpectBound 0, 1, 100.0#
4230             ExpectBound 1, 1, 60.0#
4231             ExpectBound 2, 1, 2.0#
4232             ExpectSheet "bend_radius", 1.0#
4233             ExpectSheet "k_factor", 0.44#
4234             ExpectSheet "thickness", 2.0#
        Case 39
4236             ExpectVolume 15000.0#
4237             ExpectBound 0, -1, 0.0#
4238             ExpectBound 1, -1, 0.0#
4239             ExpectBound 2, -1, 0.0#
4240             ExpectBound 0, 1, 100.0#
4241             ExpectBound 1, 1, 60.0#
4242             ExpectBound 2, 1, 2.5#
4243             ExpectSheet "bend_radius", 1.0#
4244             ExpectSheet "k_factor", 0.44#
4245             ExpectSheet "thickness", 2.5#
        Case 40
4247             ExpectVolume 15428.32#
4248             ExpectBound 0, -1, 0.0#
4249             ExpectBound 1, -1, 0.0#
4250             ExpectBound 2, -1, 0.0#
4251             ExpectBound 0, 1, 100.0#
4252             ExpectBound 2, 1, 20.0#
4253             ExpectSheet "bend_radius", 1.0#
4254             ExpectSheet "k_factor", 0.44#
4255             ExpectSheet "thickness", 2.0#
        Case 41
4257             ExpectVolume 16428.32#
4258             ExpectBound 0, -1, 0.0#
4259             ExpectBound 1, -1, 0.0#
4260             ExpectBound 2, -1, 0.0#
4261             ExpectBound 0, 1, 100.0#
4262             ExpectBound 2, 1, 25.0#
4263             ExpectSheet "bend_radius", 1.0#
4264             ExpectSheet "k_factor", 0.44#
4265             ExpectSheet "thickness", 2.0#
        Case 42
4267             ExpectSheet "bend_radius", 1.0#
4268             ExpectSheet "k_factor", 0.44#
4269             ExpectSheet "thickness", 2.0#
        Case 43
4271             ExpectSheet "bend_radius", 1.0#
4272             ExpectSheet "k_factor", 0.44#
4273             ExpectSheet "thickness", 2.0#
        Case 44
4275             ExpectSheet "bend_radius", 1.0#
4276             ExpectSheet "k_factor", 0.44#
4277             ExpectSheet "thickness", 2.0#
        Case 45
4279             ExpectBound 0, -1, 0.0#
4280             ExpectBound 1, -1, 0.0#
4281             ExpectBound 2, -1, 0.0#
4282             ExpectBound 0, 1, 100.0#
4283             ExpectBound 2, 1, 20.0#
4284             ExpectSheet "bend_radius", 1.0#
4285             ExpectSheet "k_factor", 0.44#
4286             ExpectSheet "thickness", 2.0#
        Case 46
4288             ExpectBound 0, -1, 0.0#
4289             ExpectBound 1, -1, 0.0#
4290             ExpectBound 2, -1, 0.0#
4291             ExpectBound 0, 1, 100.0#
4292             ExpectBound 2, 1, 20.0#
4293             ExpectSheet "bend_radius", 1.0#
4294             ExpectSheet "k_factor", 0.44#
4295             ExpectSheet "thickness", 2.0#
        Case 47
4297             ExpectVolume 15428.32#
4298             ExpectBound 0, -1, 0.0#
4299             ExpectBound 1, -1, 0.0#
4300             ExpectBound 2, -1, 0.0#
4301             ExpectBound 0, 1, 100.0#
4302             ExpectBound 2, 1, 20.0#
4303             ExpectSheet "bend_radius", 1.0#
4304             ExpectSheet "k_factor", 0.44#
4305             ExpectSheet "thickness", 2.0#
        Case 49
4307             ExpectBound 0, -1, 0.0#
4308             ExpectBound 1, -1, 0.0#
4309             ExpectBound 2, -1, 0.0#
4310             ExpectBound 2, 1, 20.0#
4311             ExpectSheet "bend_radius", 1.0#
4312             ExpectSheet "k_factor", 0.44#
4313             ExpectSheet "thickness", 2.0#
        Case 50
4315             ExpectBound 0, -1, 0.0#
4316             ExpectBound 1, -1, 0.0#
4317             ExpectBound 2, -1, 0.0#
4318             ExpectBound 2, 1, 20.0#
4319             ExpectSheet "bend_radius", 1.0#
4320             ExpectSheet "k_factor", 0.44#
4321             ExpectSheet "thickness", 2.0#
        Case 51
4323             ExpectBound 0, -1, 0.0#
4324             ExpectBound 1, -1, 0.0#
4325             ExpectBound 2, -1, 0.0#
4326             ExpectBound 2, 1, 20.0#
4327             ExpectSheet "bend_radius", 1.0#
4328             ExpectSheet "k_factor", 0.44#
4329             ExpectSheet "thickness", 2.0#
        Case 52
4331             ExpectBound 0, -1, 0.0#
4332             ExpectBound 1, -1, 0.0#
4333             ExpectBound 2, -1, 0.0#
4334             ExpectBound 2, 1, 20.0#
4335             ExpectSheet "bend_radius", 1.0#
4336             ExpectSheet "k_factor", 0.44#
4337             ExpectSheet "thickness", 2.0#
        Case 53
4339             ExpectBound 0, -1, 0.0#
4340             ExpectBound 1, -1, 0.0#
4341             ExpectBound 2, -1, 0.0#
4342             ExpectBound 2, 1, 20.0#
4343             ExpectSheet "bend_radius", 1.0#
4344             ExpectSheet "k_factor", 0.44#
4345             ExpectSheet "thickness", 2.0#
        Case 54
4347             ExpectBound 0, -1, 0.0#
4348             ExpectBound 1, -1, 0.0#
4349             ExpectBound 2, -1, 0.0#
4350             ExpectBound 2, 1, 20.0#
4351             ExpectSheet "bend_radius", 1.0#
4352             ExpectSheet "k_factor", 0.44#
4353             ExpectSheet "thickness", 2.0#
        Case 55
4355             ExpectVolume 16970.8#
4356             ExpectSheet "bend_radius", 1.0#
4357             ExpectSheet "k_factor", 0.44#
4358             ExpectSheet "thickness", 2.0#
        Case 56
4360             ExpectVolume 17027.88#
4361             ExpectSheet "bend_radius", 1.0#
4362             ExpectSheet "k_factor", 0.44#
4363             ExpectSheet "thickness", 2.0#
        Case 60
4365             ExpectVolume 16970.8#
4366             ExpectSheet "bend_radius", 1.0#
4367             ExpectSheet "k_factor", 0.44#
4368             ExpectSheet "thickness", 2.0#
        Case 61
4370             ExpectSheet "bend_radius", 1.0#
4371             ExpectSheet "k_factor", 0.44#
4372             ExpectSheet "thickness", 2.0#
        Case 62
4374             ExpectBound 0, -1, 0.0#
4375             ExpectBound 1, -1, 0.0#
4376             ExpectBound 2, -1, 0.0#
4377             ExpectBound 2, 1, 20.0#
4378             ExpectSheet "bend_radius", 1.0#
4379             ExpectSheet "k_factor", 0.44#
4380             ExpectSheet "thickness", 2.0#
        Case 63
4382             ExpectVolume 15428.32#
4383             ExpectSheet "bend_radius", 1.0#
4384             ExpectSheet "k_factor", 0.44#
4385             ExpectSheet "thickness", 2.0#
        Case 64
4387             ExpectVolume 15428.32#
4388             ExpectSheet "bend_radius", 1.0#
4389             ExpectSheet "k_factor", 0.44#
4390             ExpectSheet "thickness", 2.0#
        Case 65
4392             ExpectVolume 15428.32#
4393             ExpectSheet "bend_radius", 1.0#
4394             ExpectSheet "k_factor", 0.44#
4395             ExpectSheet "thickness", 2.0#
        Case 66
4397             ExpectVolume 15428.32#
4398             ExpectSheet "bend_radius", 1.0#
4399             ExpectSheet "k_factor", 0.44#
4400             ExpectSheet "thickness", 2.0#
        Case 67
4402             ExpectVolume 11996.14#
4403             ExpectBound 0, -1, 0.0#
4404             ExpectBound 1, -1, 0.0#
4405             ExpectBound 2, -1, 0.0#
4406             ExpectBound 0, 1, 100.0#
4407             ExpectBound 1, 1, 60.0#
4408             ExpectBound 2, 1, 2.0#
4409             ExpectSheet "bend_radius", 1.0#
4410             ExpectSheet "k_factor", 0.44#
4411             ExpectSheet "thickness", 2.0#
        Case 68
4413             ExpectVolume 11989.27#
4414             ExpectBound 0, -1, 0.0#
4415             ExpectBound 1, -1, 0.0#
4416             ExpectBound 2, -1, 0.0#
4417             ExpectBound 0, 1, 100.0#
4418             ExpectBound 1, 1, 60.0#
4419             ExpectBound 2, 1, 2.0#
4420             ExpectSheet "bend_radius", 1.0#
4421             ExpectSheet "k_factor", 0.44#
4422             ExpectSheet "thickness", 2.0#
        Case 69
4424             ExpectVolume 11984.55#
4425             ExpectBound 0, -1, 0.0#
4426             ExpectBound 1, -1, 0.0#
4427             ExpectBound 2, -1, 0.0#
4428             ExpectBound 0, 1, 100.0#
4429             ExpectBound 1, 1, 60.0#
4430             ExpectBound 2, 1, 2.0#
4431             ExpectSheet "bend_radius", 1.0#
4432             ExpectSheet "k_factor", 0.44#
4433             ExpectSheet "thickness", 2.0#
        Case 70
4435             ExpectVolume 11943.45#
4436             ExpectBound 0, -1, 0.0#
4437             ExpectBound 1, -1, 0.0#
4438             ExpectBound 2, -1, 0.0#
4439             ExpectBound 0, 1, 100.0#
4440             ExpectBound 1, 1, 60.0#
4441             ExpectBound 2, 1, 2.0#
4442             ExpectSheet "bend_radius", 1.0#
4443             ExpectSheet "k_factor", 0.44#
4444             ExpectSheet "thickness", 2.0#
        Case 71
4446             ExpectVolume 11830.35#
4447             ExpectBound 0, -1, 0.0#
4448             ExpectBound 1, -1, 0.0#
4449             ExpectBound 2, -1, 0.0#
4450             ExpectBound 0, 1, 100.0#
4451             ExpectBound 1, 1, 60.0#
4452             ExpectBound 2, 1, 2.0#
4453             ExpectSheet "bend_radius", 1.0#
4454             ExpectSheet "k_factor", 0.44#
4455             ExpectSheet "thickness", 2.0#
        Case 72
4457             ExpectVolume 11660.71#
4458             ExpectBound 0, -1, 0.0#
4459             ExpectBound 1, -1, 0.0#
4460             ExpectBound 2, -1, 0.0#
4461             ExpectBound 0, 1, 100.0#
4462             ExpectBound 1, 1, 60.0#
4463             ExpectBound 2, 1, 2.0#
4464             ExpectSheet "bend_radius", 1.0#
4465             ExpectSheet "k_factor", 0.44#
4466             ExpectSheet "thickness", 2.0#
        Case 73
4468             ExpectVolume 11660.71#
4469             ExpectBound 0, -1, 0.0#
4470             ExpectBound 1, -1, 0.0#
4471             ExpectBound 2, -1, 0.0#
4472             ExpectBound 0, 1, 100.0#
4473             ExpectBound 1, 1, 60.0#
4474             ExpectBound 2, 1, 2.0#
4475             ExpectSheet "bend_radius", 1.0#
4476             ExpectSheet "k_factor", 0.44#
4477             ExpectSheet "thickness", 2.0#
        Case 97
4479             ExpectVolume 792.06#
4480             ExpectBound 0, -1, -11.0#
4481             ExpectBound 1, -1, -0.997#
4482             ExpectBound 2, -1, -11.0#
4483             ExpectBound 0, 1, 11.0#
4484             ExpectBound 1, 1, 20.997#
4485             ExpectBound 2, 1, 11.0#
        Case 98
4487             ExpectVolume 792.06#
4488             ExpectBound 0, -1, -11.0#
4489             ExpectBound 1, -1, -20.997#
4490             ExpectBound 2, -1, -11.0#
4491             ExpectBound 0, 1, 11.0#
4492             ExpectBound 1, 1, 0.997#
4493             ExpectBound 2, 1, 11.0#
        Case 99
4495             ExpectVolume 792.06#
4496             ExpectBound 0, -1, -11.0#
4497             ExpectBound 1, -1, -0.997#
4498             ExpectBound 2, -1, -11.0#
4499             ExpectBound 0, 1, 11.0#
4500             ExpectBound 1, 1, 20.997#
4501             ExpectBound 2, 1, 11.0#
        Case 100
4503             ExpectVolume 792.06#
4504             ExpectBound 0, -1, -11.0#
4505             ExpectBound 1, -1, -0.997#
4506             ExpectBound 2, -1, -11.0#
4507             ExpectBound 0, 1, 11.0#
4508             ExpectBound 1, 1, 20.997#
4509             ExpectBound 2, 1, 11.0#
        Case 101
4511             ExpectVolume 792.06#
4512             ExpectBound 0, -1, -11.0#
4513             ExpectBound 1, -1, -0.997#
4514             ExpectBound 2, -1, -11.0#
4515             ExpectBound 0, 1, 11.0#
4516             ExpectBound 1, 1, 20.997#
4517             ExpectBound 2, 1, 11.0#
        Case 102
4519             ExpectVolume 1580.51#
4520             ExpectBound 1, -1, -1.0#
4521             ExpectBound 1, 1, 1.0#
4522             ExpectSize 0, 59.512#
4523             ExpectSize 1, 2.0#
4524             ExpectSize 2, 57.023#
        Case 103
4526             ExpectBound 1, -1, -0.997#
4527             ExpectBound 1, 1, 20.998#
4528             ExpectSize 0, 28.612#
4529             ExpectSize 1, 21.995#
4530             ExpectSize 2, 28.173#
        Case 104
4532             ExpectBound 0, -1, -11.0#
4533             ExpectBound 1, -1, -0.997#
4534             ExpectBound 2, -1, -11.0#
4535             ExpectBound 0, 1, 11.0#
4536             ExpectBound 2, 1, 11.0#
        Case 105
4538             ExpectVolume 9608.63#
4539             ExpectBound 0, -1, 0.0#
4540             ExpectBound 1, -1, 0.0#
4541             ExpectBound 2, -1, 0.0#
4542             ExpectBound 0, 1, 40.0#
4543             ExpectBound 1, 1, 30.0#
4544             ExpectBound 2, 1, 30.0#
    End Select
4546     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
4550     Select Case index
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
4567     Select Case index
        Case 49
4569             If number = 1 Then CandidateName = "length-less-thickness"
4570             If number = 2 Then CandidateName = "profile-less-thickness"
4571             If number = 3 Then CandidateName = "offset-less-thickness"
4572             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
4574             If number = 1 Then CandidateName = "length-less-thickness"
4575             If number = 2 Then CandidateName = "profile-less-thickness"
4576             If number = 3 Then CandidateName = "offset-less-thickness"
4577             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
4579             If number = 1 Then CandidateName = "length-less-thickness"
4580             If number = 2 Then CandidateName = "profile-less-thickness"
4581             If number = 3 Then CandidateName = "offset-less-thickness"
4582             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
4584             If number = 1 Then CandidateName = "length-less-thickness"
4585             If number = 2 Then CandidateName = "profile-less-thickness"
4586             If number = 3 Then CandidateName = "offset-less-thickness"
4587             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
4589             If number = 1 Then CandidateName = "length-less-thickness"
4590             If number = 2 Then CandidateName = "profile-less-thickness"
4591             If number = 3 Then CandidateName = "offset-less-thickness"
4592             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
4594             If number = 1 Then CandidateName = "length-less-thickness"
4595             If number = 2 Then CandidateName = "profile-less-thickness"
4596             If number = 3 Then CandidateName = "offset-less-thickness"
4597             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
4599             If number = 1 Then CandidateName = "reverse-false"
4600             If number = 2 Then CandidateName = "reverse-true"
4601             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4602             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
4604             If number = 1 Then CandidateName = "reverse-false"
4605             If number = 2 Then CandidateName = "reverse-true"
4606             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4607             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
4609             If number = 1 Then CandidateName = "reverse-false"
4610             If number = 2 Then CandidateName = "reverse-true"
4611             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4612             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
4614             If number = 1 Then CandidateName = "reverse-false"
4615             If number = 2 Then CandidateName = "reverse-true"
4616             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4617             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
4619             If number = 1 Then CandidateName = "length-less-thickness"
4620             If number = 2 Then CandidateName = "profile-less-thickness"
4621             If number = 3 Then CandidateName = "offset-less-thickness"
4622             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
4624             If number = 1 Then CandidateName = "edge-distance-align1"
4625             If number = 2 Then CandidateName = "edge-distance-align2"
4626             If number = 3 Then CandidateName = "face-distance-align1"
4627             If number = 4 Then CandidateName = "face-distance-align2"
4628             If number = 5 Then CandidateName = "face-distance-flip"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
4633     Select Case index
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
4745     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4749     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4755     Select Case index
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
4831             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4832             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
4834             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4835             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
4837             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4838             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
4840             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4841             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
4843             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4844             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
4846             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4847             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
4849             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4850             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
4852             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4853             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
4855             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4856             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
4858             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4859             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
4861             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4862             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
4864             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4865             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
4867             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4868             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
4870             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4871             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
4873             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4874             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
4876             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4877             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
4879             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4880             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
4882             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4883             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
4885             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4886             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
4888             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4889             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
4891             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4892             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
4894             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4895             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
4897             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4898             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
4909             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
4914     Select Case index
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
4947     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4950     doc.ClearSelection2 True
4951     StartSketch "XY", Nothing, 0.0#
4952     p = LocalPoint(0.0#, 0.0#, 0.0#)
4953     q = p
4954     p(0) = p(0) - 0.01#
4955     p(1) = p(1) - 0.015#
4956     q(0) = q(0) + 0.01#
4957     q(1) = q(1) + 0.015#
4958     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4959     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4961     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4962     EndEntity
4963     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4964     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4965     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4967     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4969     doc.SketchManager.InsertSketch True
4970     Set feature = NewestFeature()
4971     Remember "0", feature
4972     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4975     doc.ClearSelection2 True
4976     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4978     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4980     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4981     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4989     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4992     doc.ClearSelection2 True
4993     StartSketch "XY", Nothing, 0.0#
4994     p = LocalPoint(0.0#, 0.0#, 0.0#)
4995     q = p
4996     p(0) = p(0) - 0.01#
4997     p(1) = p(1) - 0.015#
4998     q(0) = q(0) + 0.01#
4999     q(1) = q(1) + 0.015#
5000     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5001     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5003     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5004     EndEntity
5005     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5006     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5007     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5009     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5011     doc.SketchManager.InsertSketch True
5012     Set feature = NewestFeature()
5013     Remember "0", feature
5014     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5017     doc.ClearSelection2 True
5018     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5020     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5022     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5023     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5032     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5035     doc.ClearSelection2 True
5036     StartSketch "XZ", Nothing, 0.0#
5037     p = LocalPoint(0.02#, 0.0#, 0.0#)
5038     q = LocalPoint(0.03#, 0.0#, 0.04#)
5039     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5040     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5042     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5043     EndEntity
5044     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5045     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5046     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5048     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5050     doc.SketchManager.InsertSketch True
5051     Set feature = NewestFeature()
5052     Remember "0", feature
5053     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5056     doc.ClearSelection2 True
5057     Set feature = Ref("last")
5058     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5060     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5062     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5064     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5066     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5067     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5076     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5079     doc.ClearSelection2 True
5080     StartSketch "XZ", Nothing, 0.0#
5081     p = LocalPoint(0.02#, 0.0#, 0.0#)
5082     q = LocalPoint(0.03#, 0.0#, 0.04#)
5083     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5084     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5086     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5087     EndEntity
5088     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5089     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5090     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5092     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5094     doc.SketchManager.InsertSketch True
5095     Set feature = NewestFeature()
5096     Remember "0", feature
5097     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5100     doc.ClearSelection2 True
5101     Set feature = Ref("last")
5102     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5104     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5106     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5108     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5110     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5111     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5120     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5123     doc.ClearSelection2 True
5124     StartSketch "XY", Nothing, 0.0#
5125     p = LocalPoint(0.0#, 0.0#, 0.0#)
5126     q = p
5127     p(0) = p(0) - 0.01#
5128     p(1) = p(1) - 0.015#
5129     q(0) = q(0) + 0.01#
5130     q(1) = q(1) + 0.015#
5131     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5132     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5134     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5135     EndEntity
5136     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5137     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5138     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5140     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5142     doc.SketchManager.InsertSketch True
5143     Set feature = NewestFeature()
5144     Remember "0", feature
5145     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5148     doc.ClearSelection2 True
5149     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5151     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5153     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5154     Remember "1", feature
5155     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5158     doc.ClearSelection2 True
5159     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5160     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5162     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5163     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5172     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5175     doc.ClearSelection2 True
5176     StartSketch "XY", Nothing, 0.0#
5177     p = LocalPoint(0.0#, 0.0#, 0.0#)
5178     q = p
5179     p(0) = p(0) - 0.01#
5180     p(1) = p(1) - 0.015#
5181     q(0) = q(0) + 0.01#
5182     q(1) = q(1) + 0.015#
5183     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5184     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5186     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5187     EndEntity
5188     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5189     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5190     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5192     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5194     doc.SketchManager.InsertSketch True
5195     Set feature = NewestFeature()
5196     Remember "0", feature
5197     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5200     doc.ClearSelection2 True
5201     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5203     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5205     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5206     Remember "1", feature
5207     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5208     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5210     doc.ClearSelection2 True
5211     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5212     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5214     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5215     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5223     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5226     doc.ClearSelection2 True
5227     StartSketch "XY", Nothing, 0.0#
5228     p = LocalPoint(0.0#, 0.0#, 0.0#)
5229     q = p
5230     p(0) = p(0) - 0.01#
5231     p(1) = p(1) - 0.015#
5232     q(0) = q(0) + 0.01#
5233     q(1) = q(1) + 0.015#
5234     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5235     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5237     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5238     EndEntity
5239     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5240     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5241     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5243     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5245     doc.SketchManager.InsertSketch True
5246     Set feature = NewestFeature()
5247     Remember "0", feature
5248     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5251     doc.ClearSelection2 True
5252     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5254     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5256     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5257     Remember "1", feature
5258     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5261     doc.ClearSelection2 True
5262     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5264     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5265     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5266     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5274     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5277     doc.ClearSelection2 True
5278     StartSketch "XY", Nothing, 0.0#
5279     p = LocalPoint(0.0#, 0.0#, 0.0#)
5280     q = p
5281     p(0) = p(0) - 0.01#
5282     p(1) = p(1) - 0.015#
5283     q(0) = q(0) + 0.01#
5284     q(1) = q(1) + 0.015#
5285     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5286     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5288     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5289     EndEntity
5290     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5291     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5292     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5294     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5296     doc.SketchManager.InsertSketch True
5297     Set feature = NewestFeature()
5298     Remember "0", feature
5299     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5302     doc.ClearSelection2 True
5303     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5305     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5307     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5308     Remember "1", feature
5309     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5312     doc.ClearSelection2 True
5313     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5315     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5316     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5317     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5325     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5328     doc.ClearSelection2 True
5329     StartSketch "XY", Nothing, 0.0#
5330     p = LocalPoint(0.0#, 0.0#, 0.0#)
5331     q = p
5332     p(0) = p(0) - 0.01#
5333     p(1) = p(1) - 0.015#
5334     q(0) = q(0) + 0.01#
5335     q(1) = q(1) + 0.015#
5336     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5337     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5339     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5340     EndEntity
5341     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5342     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5343     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5345     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5347     doc.SketchManager.InsertSketch True
5348     Set feature = NewestFeature()
5349     Remember "0", feature
5350     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5351     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5353     doc.ClearSelection2 True
5354     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5356     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5358     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5359     Remember "1", feature
5360     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5361     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5363     doc.ClearSelection2 True
5364     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5365     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5367     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5368     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5369     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5379     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5382     doc.ClearSelection2 True
5383     StartSketch "XY", Nothing, 0.0#
5384     p = LocalPoint(0.0#, 0.0#, 0.0#)
5385     q = p
5386     p(0) = p(0) - 0.01#
5387     p(1) = p(1) - 0.015#
5388     q(0) = q(0) + 0.01#
5389     q(1) = q(1) + 0.015#
5390     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5391     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5393     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5394     EndEntity
5395     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5396     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5397     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5399     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5401     doc.SketchManager.InsertSketch True
5402     Set feature = NewestFeature()
5403     Remember "0", feature
5404     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5407     doc.ClearSelection2 True
5408     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5410     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5412     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5413     Remember "1", feature
5414     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5415     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5417     doc.ClearSelection2 True
5418     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5419     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5420     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5421     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5423     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5424     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5425     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5426     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5427     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5437     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5440     doc.ClearSelection2 True
5441     StartSketch "XY", Nothing, 0.0#
5442     p = LocalPoint(0.0#, 0.0#, 0.0#)
5443     q = p
5444     p(0) = p(0) - 0.01#
5445     p(1) = p(1) - 0.015#
5446     q(0) = q(0) + 0.01#
5447     q(1) = q(1) + 0.015#
5448     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5449     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5451     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5452     EndEntity
5453     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5454     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5455     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5457     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5459     doc.SketchManager.InsertSketch True
5460     Set feature = NewestFeature()
5461     Remember "0", feature
5462     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5465     doc.ClearSelection2 True
5466     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5468     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5470     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5471     Remember "1", feature
5472     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5475     doc.ClearSelection2 True
5476     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5477     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5478     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5479     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5481     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5482     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5483     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5484     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5485     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5493     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5496     doc.ClearSelection2 True
5497     StartSketch "XY", Nothing, 0.0#
5498     p = LocalPoint(0.0#, 0.0#, 0.0#)
5499     q = p
5500     p(0) = p(0) - 0.01#
5501     p(1) = p(1) - 0.015#
5502     q(0) = q(0) + 0.01#
5503     q(1) = q(1) + 0.015#
5504     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5505     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5507     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5508     EndEntity
5509     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5510     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5511     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5513     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5515     doc.SketchManager.InsertSketch True
5516     Set feature = NewestFeature()
5517     Remember "0", feature
5518     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5521     doc.ClearSelection2 True
5522     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5524     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5526     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5527     Remember "1", feature
5528     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5531     doc.ClearSelection2 True
5532     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5534     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5535     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5536     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5544     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5545     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5547     doc.ClearSelection2 True
5548     StartSketch "XY", Nothing, 0.0#
5549     p = LocalPoint(0.0#, 0.0#, 0.0#)
5550     q = p
5551     p(0) = p(0) - 0.01#
5552     p(1) = p(1) - 0.015#
5553     q(0) = q(0) + 0.01#
5554     q(1) = q(1) + 0.015#
5555     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5556     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5558     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5559     EndEntity
5560     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5561     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5562     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5564     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5566     doc.SketchManager.InsertSketch True
5567     Set feature = NewestFeature()
5568     Remember "0", feature
5569     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5570     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5572     doc.ClearSelection2 True
5573     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5575     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5577     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5578     Remember "1", feature
5579     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5580     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5582     doc.ClearSelection2 True
5583     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5585     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5586     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5587     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5595     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5598     doc.ClearSelection2 True
5599     StartSketch "XY", Nothing, 0.0#
5600     p = LocalPoint(0.0#, 0.0#, 0.0#)
5601     q = p
5602     p(0) = p(0) - 0.01#
5603     p(1) = p(1) - 0.015#
5604     q(0) = q(0) + 0.01#
5605     q(1) = q(1) + 0.015#
5606     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5607     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5609     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5610     EndEntity
5611     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5612     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5613     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5615     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5617     doc.SketchManager.InsertSketch True
5618     Set feature = NewestFeature()
5619     Remember "0", feature
5620     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5623     doc.ClearSelection2 True
5624     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5626     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5628     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5629     Remember "1", feature
5630     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5631     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5633     doc.ClearSelection2 True
5634     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5635     If swMajor >= 34 Then
5636         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5638         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5641         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5643     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5644     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5652     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5653     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5655     doc.ClearSelection2 True
5656     StartSketch "XY", Nothing, 0.0#
5657     p = LocalPoint(0.0#, 0.0#, 0.0#)
5658     q = p
5659     p(0) = p(0) - 0.01#
5660     p(1) = p(1) - 0.015#
5661     q(0) = q(0) + 0.01#
5662     q(1) = q(1) + 0.015#
5663     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5664     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5666     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5667     EndEntity
5668     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5669     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5670     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5672     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5674     doc.SketchManager.InsertSketch True
5675     Set feature = NewestFeature()
5676     Remember "0", feature
5677     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5678     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5680     doc.ClearSelection2 True
5681     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5683     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5685     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5686     Remember "1", feature
5687     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5690     doc.ClearSelection2 True
5691     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5692     If swMajor >= 34 Then
5693         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5695         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5698         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5700     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5701     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5709     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5712     doc.ClearSelection2 True
5713     StartSketch "XY", Nothing, 0.0#
5714     p = LocalPoint(0.0#, 0.0#, 0.0#)
5715     q = p
5716     p(0) = p(0) - 0.01#
5717     p(1) = p(1) - 0.015#
5718     q(0) = q(0) + 0.01#
5719     q(1) = q(1) + 0.015#
5720     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5721     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5723     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5724     EndEntity
5725     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5726     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5727     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5729     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5731     doc.SketchManager.InsertSketch True
5732     Set feature = NewestFeature()
5733     Remember "0", feature
5734     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5737     doc.ClearSelection2 True
5738     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5740     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5742     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5743     Remember "1", feature
5744     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5747     doc.ClearSelection2 True
5748     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5749     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5750     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5758     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5761     doc.ClearSelection2 True
5762     StartSketch "XY", Nothing, 0.0#
5763     p = LocalPoint(0.0#, 0.0#, 0.0#)
5764     q = p
5765     p(0) = p(0) - 0.01#
5766     p(1) = p(1) - 0.015#
5767     q(0) = q(0) + 0.01#
5768     q(1) = q(1) + 0.015#
5769     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5770     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5772     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5773     EndEntity
5774     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5775     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5776     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5778     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5780     doc.SketchManager.InsertSketch True
5781     Set feature = NewestFeature()
5782     Remember "0", feature
5783     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5786     doc.ClearSelection2 True
5787     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5789     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5791     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5792     Remember "1", feature
5793     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5796     doc.ClearSelection2 True
5797     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5798     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5799     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5807     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5810     doc.ClearSelection2 True
5811     StartSketch "XY", Nothing, 0.0#
5812     p = LocalPoint(0.0#, 0.0#, 0.0#)
5813     q = p
5814     p(0) = p(0) - 0.01#
5815     p(1) = p(1) - 0.015#
5816     q(0) = q(0) + 0.01#
5817     q(1) = q(1) + 0.015#
5818     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5819     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5821     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5822     EndEntity
5823     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5824     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5825     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5827     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5829     doc.SketchManager.InsertSketch True
5830     Set feature = NewestFeature()
5831     Remember "0", feature
5832     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5835     doc.ClearSelection2 True
5836     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5838     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5840     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5841     Remember "1", feature
5842     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
5843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5845     doc.ClearSelection2 True
5846     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5848     doc.InsertFeatureShell 0.0015#, False
5849     Set feature = NewestFeature()
5850     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5852     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5853     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5861     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5864     doc.ClearSelection2 True
5865     StartSketch "XY", Nothing, 0.0#
5866     p = LocalPoint(0.0#, 0.0#, 0.0#)
5867     q = p
5868     p(0) = p(0) - 0.01#
5869     p(1) = p(1) - 0.015#
5870     q(0) = q(0) + 0.01#
5871     q(1) = q(1) + 0.015#
5872     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5873     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5875     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5876     EndEntity
5877     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5878     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5879     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5881     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5883     doc.SketchManager.InsertSketch True
5884     Set feature = NewestFeature()
5885     Remember "0", feature
5886     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5887     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5889     doc.ClearSelection2 True
5890     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5892     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5894     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5895     Remember "1", feature
5896     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
5897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5899     doc.ClearSelection2 True
5900     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5902     doc.InsertFeatureShell 0.002#, False
5903     Set feature = NewestFeature()
5904     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5906     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5907     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5918     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5921     doc.ClearSelection2 True
5922     StartSketch "XY", Nothing, 0.0#
5923     p = LocalPoint(0.0#, 0.0#, 0.0#)
5924     q = LocalPoint(0.06#, 0.04#, 0.0#)
5925     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5926     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5928     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5929     EndEntity
5930     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5931     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5932     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5934     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5936     doc.SketchManager.InsertSketch True
5937     Set feature = NewestFeature()
5938     Remember "0", feature
5939     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5940     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5942     doc.ClearSelection2 True
5943     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5945     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5947     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5948     Remember "1", feature
5949     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5952     doc.ClearSelection2 True
5953     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5954     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5956     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5957     Remember "hole", feature
5958     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5961     doc.ClearSelection2 True
5962     Set axis1 = WorldAxis(1, 0, 0)
5963     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5965     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5967     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5969     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5970     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5972     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5974     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5975     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5986     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5989     doc.ClearSelection2 True
5990     StartSketch "XY", Nothing, 0.0#
5991     p = LocalPoint(0.0#, 0.0#, 0.0#)
5992     q = LocalPoint(0.06#, 0.04#, 0.0#)
5993     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5994     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5996     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5997     EndEntity
5998     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5999     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6000     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6002     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6004     doc.SketchManager.InsertSketch True
6005     Set feature = NewestFeature()
6006     Remember "0", feature
6007     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6010     doc.ClearSelection2 True
6011     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6013     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6015     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6016     Remember "1", feature
6017     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6018     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6020     doc.ClearSelection2 True
6021     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6022     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6024     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6025     Remember "hole", feature
6026     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6029     doc.ClearSelection2 True
6030     Set axis1 = WorldAxis(1, 0, 0)
6031     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6033     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6035     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6037     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6038     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6040     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6042     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6043     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6052     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6055     doc.ClearSelection2 True
6056     StartSketch "XY", Nothing, 0.0#
6057     p = LocalPoint(0.0#, 0.0#, 0.0#)
6058     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6059     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6061     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6062     EndEntity
6063     Require segment, "Sketch entity creation failed"
6064     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6066     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6068     doc.SketchManager.InsertSketch True
6069     Set feature = NewestFeature()
6070     Remember "0", feature
6071     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6074     doc.ClearSelection2 True
6075     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6077     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6079     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6080     Remember "1", feature
6081     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6082     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6084     doc.ClearSelection2 True
6085     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6086     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6088     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6089     Remember "hole", feature
6090     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6093     doc.ClearSelection2 True
6094     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6096     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6098     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6099     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6101     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6103     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6104     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6113     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6116     doc.ClearSelection2 True
6117     StartSketch "XY", Nothing, 0.0#
6118     p = LocalPoint(0.0#, 0.0#, 0.0#)
6119     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6120     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6122     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6123     EndEntity
6124     Require segment, "Sketch entity creation failed"
6125     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6127     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6129     doc.SketchManager.InsertSketch True
6130     Set feature = NewestFeature()
6131     Remember "0", feature
6132     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6133     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6135     doc.ClearSelection2 True
6136     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6138     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6140     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6141     Remember "1", feature
6142     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6145     doc.ClearSelection2 True
6146     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6147     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6149     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6150     Remember "hole", feature
6151     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6154     doc.ClearSelection2 True
6155     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6157     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6159     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6160     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6162     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6164     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6165     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6173     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6176     doc.ClearSelection2 True
6177     StartSketch "XY", Nothing, 0.0#
6178     p = LocalPoint(0.0#, 0.0#, 0.0#)
6179     q = p
6180     p(0) = p(0) - 0.01#
6181     p(1) = p(1) - 0.015#
6182     q(0) = q(0) + 0.01#
6183     q(1) = q(1) + 0.015#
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
6198     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6201     doc.ClearSelection2 True
6202     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6204     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6206     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6207     Remember "1", feature
6208     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6209     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6211     doc.ClearSelection2 True
6212     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6213     p = LocalPoint(0.0#, 0.015#, 0.005#)
6214     q = p
6215     p(0) = p(0) - 0.0025#
6216     p(1) = p(1) - 0.0025#
6217     q(0) = q(0) + 0.0025#
6218     q(1) = q(1) + 0.0025#
6219     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6220     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6222     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6223     EndEntity
6224     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6225     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6226     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6228     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6230     doc.SketchManager.InsertSketch True
6231     Set feature = NewestFeature()
6232     Remember "boss_profile", feature
6233     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6236     doc.ClearSelection2 True
6237     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6239     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6241     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6242     Remember "boss", feature
6243     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6246     doc.ClearSelection2 True
6247     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6249     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6251     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6252     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6254     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6256     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6257     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6265     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6268     doc.ClearSelection2 True
6269     StartSketch "XY", Nothing, 0.0#
6270     p = LocalPoint(0.0#, 0.0#, 0.0#)
6271     q = p
6272     p(0) = p(0) - 0.01#
6273     p(1) = p(1) - 0.015#
6274     q(0) = q(0) + 0.01#
6275     q(1) = q(1) + 0.015#
6276     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6277     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6279     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6280     EndEntity
6281     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6282     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6283     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6285     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6287     doc.SketchManager.InsertSketch True
6288     Set feature = NewestFeature()
6289     Remember "0", feature
6290     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6293     doc.ClearSelection2 True
6294     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6296     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6298     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6299     Remember "1", feature
6300     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6303     doc.ClearSelection2 True
6304     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6305     p = LocalPoint(0.0#, 0.015#, 0.005#)
6306     q = p
6307     p(0) = p(0) - 0.003#
6308     p(1) = p(1) - 0.0025#
6309     q(0) = q(0) + 0.003#
6310     q(1) = q(1) + 0.0025#
6311     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6312     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6314     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6315     EndEntity
6316     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6317     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6318     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6320     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6322     doc.SketchManager.InsertSketch True
6323     Set feature = NewestFeature()
6324     Remember "boss_profile", feature
6325     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6328     doc.ClearSelection2 True
6329     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6331     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6333     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6334     Remember "boss", feature
6335     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6338     doc.ClearSelection2 True
6339     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6341     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6343     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6344     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6346     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6348     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6349     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6358     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6361     doc.ClearSelection2 True
6362     StartSketch "XY", Nothing, 0.0#
6363     p = LocalPoint(0.0#, 0.0#, 0.0#)
6364     q = LocalPoint(0.03#, 0.0#, 0.0#)
6365     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6366     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6368     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6369     EndEntity
6370     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6372     segment.ConstructionGeometry = False
6373     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6374     p = LocalPoint(0.03#, 0.0#, 0.0#)
6375     q = LocalPoint(0.04#, 0.01#, 0.0#)
6376     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6377     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6378     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6380     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6381     EndEntity
6382     Require segment, "Sketch entity creation failed"
6383     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6384     p = LocalPoint(0.04#, 0.01#, 0.0#)
6385     q = LocalPoint(0.04#, 0.03#, 0.0#)
6386     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6387     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6389     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6390     EndEntity
6391     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6393     segment.ConstructionGeometry = False
6394     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6396     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6398     doc.SketchManager.InsertSketch True
6399     Set feature = NewestFeature()
6400     Remember "path", feature
6401     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6404     doc.ClearSelection2 True
6405     StartSketch "YZ", Nothing, 0.0#
6406     p = LocalPoint(0.0#, 0.0#, 0.0#)
6407     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6408     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6410     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6411     EndEntity
6412     Require segment, "Sketch entity creation failed"
6413     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6415     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6417     doc.SketchManager.InsertSketch True
6418     Set feature = NewestFeature()
6419     Remember "profile", feature
6420     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6421     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6423     doc.ClearSelection2 True
6424     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6426     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6427     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6429     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6431     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6432     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6441     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6442     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6444     doc.ClearSelection2 True
6445     StartSketch "XY", Nothing, 0.0#
6446     p = LocalPoint(0.0#, 0.0#, 0.0#)
6447     q = LocalPoint(0.03#, 0.0#, 0.0#)
6448     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6449     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6451     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6452     EndEntity
6453     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6455     segment.ConstructionGeometry = False
6456     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6457     p = LocalPoint(0.03#, 0.0#, 0.0#)
6458     q = LocalPoint(0.04#, 0.01#, 0.0#)
6459     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6460     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6461     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6463     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6464     EndEntity
6465     Require segment, "Sketch entity creation failed"
6466     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6467     p = LocalPoint(0.04#, 0.01#, 0.0#)
6468     q = LocalPoint(0.04#, 0.03#, 0.0#)
6469     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6470     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6472     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6473     EndEntity
6474     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6476     segment.ConstructionGeometry = False
6477     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6479     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6481     doc.SketchManager.InsertSketch True
6482     Set feature = NewestFeature()
6483     Remember "path", feature
6484     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6487     doc.ClearSelection2 True
6488     StartSketch "YZ", Nothing, 0.0#
6489     p = LocalPoint(0.0#, 0.0#, 0.0#)
6490     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6491     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6493     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6494     EndEntity
6495     Require segment, "Sketch entity creation failed"
6496     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6498     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6500     doc.SketchManager.InsertSketch True
6501     Set feature = NewestFeature()
6502     Remember "profile", feature
6503     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6504     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6506     doc.ClearSelection2 True
6507     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6509     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6510     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6512     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6514     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6515     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6524     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6525     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6527     doc.ClearSelection2 True
6528     StartSketch "XY", Nothing, 0.0#
6529     p = LocalPoint(0.0#, 0.0#, 0.0#)
6530     q = p
6531     p(0) = p(0) - 0.01#
6532     p(1) = p(1) - 0.01#
6533     q(0) = q(0) + 0.01#
6534     q(1) = q(1) + 0.01#
6535     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6536     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6538     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6539     EndEntity
6540     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6541     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6542     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6544     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6546     doc.SketchManager.InsertSketch True
6547     Set feature = NewestFeature()
6548     Remember "bottom", feature
6549     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6552     doc.ClearSelection2 True
6553     StartSketch "XY", Nothing, 0.03#
6554     p = LocalPoint(0.0#, 0.0#, 0.03#)
6555     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6556     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6558     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6559     EndEntity
6560     Require segment, "Sketch entity creation failed"
6561     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6563     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6565     doc.SketchManager.InsertSketch True
6566     Set feature = NewestFeature()
6567     Remember "top", feature
6568     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6571     doc.ClearSelection2 True
6572     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6574     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6575     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6577     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6579     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6580     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6589     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6592     doc.ClearSelection2 True
6593     StartSketch "XY", Nothing, 0.0#
6594     p = LocalPoint(0.0#, 0.0#, 0.0#)
6595     q = p
6596     p(0) = p(0) - 0.01#
6597     p(1) = p(1) - 0.01#
6598     q(0) = q(0) + 0.01#
6599     q(1) = q(1) + 0.01#
6600     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6601     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6603     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6604     EndEntity
6605     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6606     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6607     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6609     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6611     doc.SketchManager.InsertSketch True
6612     Set feature = NewestFeature()
6613     Remember "bottom", feature
6614     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6617     doc.ClearSelection2 True
6618     StartSketch "XY", Nothing, 0.04#
6619     p = LocalPoint(0.0#, 0.0#, 0.04#)
6620     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6621     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6623     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6624     EndEntity
6625     Require segment, "Sketch entity creation failed"
6626     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6628     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6630     doc.SketchManager.InsertSketch True
6631     Set feature = NewestFeature()
6632     Remember "top", feature
6633     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6636     doc.ClearSelection2 True
6637     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6639     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6640     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6642     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6644     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6645     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6654     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6657     doc.ClearSelection2 True
6658     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6660     Set feature = doc.FirstFeature()
6661     Remember "0", feature
6662     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6665     doc.ClearSelection2 True
6666     StartSketch "XY", Nothing, 0.0#
6667     p = LocalPoint(0.0#, 0.0#, 0.0#)
6668     q = p
6669     p(0) = p(0) - 0.01#
6670     p(1) = p(1) - 0.015#
6671     q(0) = q(0) + 0.01#
6672     q(1) = q(1) + 0.015#
6673     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6674     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6676     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6677     EndEntity
6678     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6679     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6680     Set widthDimension = lastDimension
6681     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6683     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6685     doc.SketchManager.InsertSketch True
6686     Set feature = NewestFeature()
6687     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6688     Set widthDimension = Nothing
6689     Remember "1", feature
6690     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6693     doc.ClearSelection2 True
6694     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6696     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6698     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6699     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6701     Set display = feature.GetFirstDisplayDimension()
6702     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6704     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6705     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6714     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6717     doc.ClearSelection2 True
6718     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6720     Set feature = doc.FirstFeature()
6721     Remember "0", feature
6722     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6725     doc.ClearSelection2 True
6726     StartSketch "XY", Nothing, 0.0#
6727     p = LocalPoint(0.0#, 0.0#, 0.0#)
6728     q = p
6729     p(0) = p(0) - 0.0125#
6730     p(1) = p(1) - 0.015#
6731     q(0) = q(0) + 0.0125#
6732     q(1) = q(1) + 0.015#
6733     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6734     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6736     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6737     EndEntity
6738     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6739     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6740     Set widthDimension = lastDimension
6741     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6743     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6745     doc.SketchManager.InsertSketch True
6746     Set feature = NewestFeature()
6747     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6748     Set widthDimension = Nothing
6749     Remember "1", feature
6750     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6753     doc.ClearSelection2 True
6754     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6756     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6758     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6759     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6761     Set display = feature.GetFirstDisplayDimension()
6762     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6764     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6765     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6772     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6775     doc.ClearSelection2 True
6776     StartSketch "XY", Nothing, 0.015#
6777     p = LocalPoint(0.0#, 0.0#, 0.015#)
6778     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6779     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6781     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6782     EndEntity
6783     Require segment, "Sketch entity creation failed"
6784     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6786     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6788     doc.SketchManager.InsertSketch True
6789     Set feature = NewestFeature()
6790     Remember "0", feature
6791     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6794     doc.ClearSelection2 True
6795     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6797     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6799     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6800     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6807     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6810     doc.ClearSelection2 True
6811     StartSketch "XY", Nothing, 0.02#
6812     p = LocalPoint(0.0#, 0.0#, 0.02#)
6813     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6814     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6816     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6817     EndEntity
6818     Require segment, "Sketch entity creation failed"
6819     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6821     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6823     doc.SketchManager.InsertSketch True
6824     Set feature = NewestFeature()
6825     Remember "0", feature
6826     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6827     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6829     doc.ClearSelection2 True
6830     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6832     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6834     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6835     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6843     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6846     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6848     doc.SketchManager.Insert3DSketch True
6849     p = Array(0.0#, 0.0#, 0.0#)
6850     q = Array(0.02#, 0.0#, 0.0#)
6851     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6852     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6854     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6855     EndEntity
6856     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6858     segment.ConstructionGeometry = False
6859     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6860     p = Array(0.02#, 0.0#, 0.0#)
6861     q = Array(0.02#, 0.02#, 0.01#)
6862     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6863     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6865     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6866     EndEntity
6867     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6869     segment.ConstructionGeometry = False
6870     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6872     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6874     doc.SketchManager.Insert3DSketch True
6875     Set feature = NewestFeature()
6876     Remember "path", feature
6877     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6878     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6880     doc.ClearSelection2 True
6881     StartSketch "YZ", Nothing, 0.0#
6882     p = LocalPoint(0.0#, 0.0#, 0.0#)
6883     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6884     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6886     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6887     EndEntity
6888     Require segment, "Sketch entity creation failed"
6889     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6891     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6893     doc.SketchManager.InsertSketch True
6894     Set feature = NewestFeature()
6895     Remember "profile", feature
6896     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6899     doc.ClearSelection2 True
6900     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6902     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6903     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6905     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6907     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6908     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6916     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6919     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6921     doc.SketchManager.Insert3DSketch True
6922     p = Array(0.0#, 0.0#, 0.0#)
6923     q = Array(0.02#, 0.0#, 0.0#)
6924     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6925     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6927     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6928     EndEntity
6929     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6931     segment.ConstructionGeometry = False
6932     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6933     p = Array(0.02#, 0.0#, 0.0#)
6934     q = Array(0.02#, 0.02#, 0.015#)
6935     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6936     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6938     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6939     EndEntity
6940     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6942     segment.ConstructionGeometry = False
6943     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6945     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6947     doc.SketchManager.Insert3DSketch True
6948     Set feature = NewestFeature()
6949     Remember "path", feature
6950     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6951     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6953     doc.ClearSelection2 True
6954     StartSketch "YZ", Nothing, 0.0#
6955     p = LocalPoint(0.0#, 0.0#, 0.0#)
6956     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6957     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6959     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6960     EndEntity
6961     Require segment, "Sketch entity creation failed"
6962     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6964     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6966     doc.SketchManager.InsertSketch True
6967     Set feature = NewestFeature()
6968     Remember "profile", feature
6969     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6972     doc.ClearSelection2 True
6973     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6975     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6976     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6978     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6980     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6981     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6990     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6991     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6993     doc.ClearSelection2 True
6994     StartSketch "XY", Nothing, 0.0#
6995     p = LocalPoint(0.0#, 0.0#, 0.0#)
6996     q = p
6997     p(0) = p(0) - 0.01#
6998     p(1) = p(1) - 0.015#
6999     q(0) = q(0) + 0.01#
7000     q(1) = q(1) + 0.015#
7001     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7002     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7004     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7005     EndEntity
7006     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7007     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7008     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7010     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7012     doc.SketchManager.InsertSketch True
7013     Set feature = NewestFeature()
7014     Remember "0", feature
7015     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7018     doc.ClearSelection2 True
7019     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7021     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7023     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7024     Remember "1", feature
7025     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7028     doc.ClearSelection2 True
7029     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7031     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7033     doc.GraphicsRedraw2
7034     Set feature = lastFeature
7035     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7044     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7045     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7047     doc.ClearSelection2 True
7048     StartSketch "XY", Nothing, 0.0#
7049     p = LocalPoint(0.0#, 0.0#, 0.0#)
7050     q = p
7051     p(0) = p(0) - 0.01#
7052     p(1) = p(1) - 0.015#
7053     q(0) = q(0) + 0.01#
7054     q(1) = q(1) + 0.015#
7055     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7056     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7058     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7059     EndEntity
7060     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7061     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7062     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7064     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7066     doc.SketchManager.InsertSketch True
7067     Set feature = NewestFeature()
7068     Remember "0", feature
7069     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7072     doc.ClearSelection2 True
7073     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7075     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7077     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7078     Remember "1", feature
7079     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7080     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7082     doc.ClearSelection2 True
7083     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7085     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7087     doc.GraphicsRedraw2
7088     Set feature = lastFeature
7089     Remember "2", feature
7090     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7093     doc.ClearSelection2 True
7094     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7096     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7098     doc.GraphicsRedraw2
7099     Set feature = lastFeature
7100     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7107     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7110     doc.ClearSelection2 True
7111     StartSketch "XY", Nothing, 0.0#
7112     p = LocalPoint(0.0#, 0.0#, 0.0#)
7113     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7114     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7116     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7117     EndEntity
7118     Require segment, "Sketch entity creation failed"
7119     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7121     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7123     doc.SketchManager.InsertSketch True
7124     Set feature = NewestFeature()
7125     Remember "0", feature
7126     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7129     doc.ClearSelection2 True
7130     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7132     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7134     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7135     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7143     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7146     doc.ClearSelection2 True
7147     StartSketch "XY", Nothing, 0.0#
7148     p = LocalPoint(0.0#, 0.0#, 0.0#)
7149     q = LocalPoint(0.1#, 0.06#, 0.0#)
7150     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7151     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7153     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7154     EndEntity
7155     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7156     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7157     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7159     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7161     doc.SketchManager.InsertSketch True
7162     Set feature = NewestFeature()
7163     Remember "0", feature
7164     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7167     doc.ClearSelection2 True
7168     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7169     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7177     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7180     doc.ClearSelection2 True
7181     StartSketch "XY", Nothing, 0.0#
7182     p = LocalPoint(0.0#, 0.0#, 0.0#)
7183     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
7197     Remember "0", feature
7198     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7201     doc.ClearSelection2 True
7202     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7203     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7212     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7215     doc.ClearSelection2 True
7216     StartSketch "XY", Nothing, 0.0#
7217     p = LocalPoint(0.0#, 0.0#, 0.0#)
7218     q = LocalPoint(0.1#, 0.06#, 0.0#)
7219     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7220     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7222     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7223     EndEntity
7224     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7225     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7226     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7228     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7230     doc.SketchManager.InsertSketch True
7231     Set feature = NewestFeature()
7232     Remember "0", feature
7233     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7236     doc.ClearSelection2 True
7237     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7238     Remember "1", feature
7239     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7242     doc.ClearSelection2 True
7243     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7244     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7245     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7254     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7257     doc.ClearSelection2 True
7258     StartSketch "XY", Nothing, 0.0#
7259     p = LocalPoint(0.0#, 0.0#, 0.0#)
7260     q = LocalPoint(0.1#, 0.06#, 0.0#)
7261     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7262     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7264     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7265     EndEntity
7266     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7267     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7268     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7270     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7272     doc.SketchManager.InsertSketch True
7273     Set feature = NewestFeature()
7274     Remember "0", feature
7275     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7278     doc.ClearSelection2 True
7279     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7280     Remember "1", feature
7281     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7284     doc.ClearSelection2 True
7285     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7286     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7287     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7296     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7299     doc.ClearSelection2 True
7300     StartSketch "XY", Nothing, 0.0#
7301     p = LocalPoint(0.0#, 0.0#, 0.0#)
7302     q = LocalPoint(0.1#, 0.06#, 0.0#)
7303     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7304     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7306     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7307     EndEntity
7308     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7309     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7310     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7312     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7314     doc.SketchManager.InsertSketch True
7315     Set feature = NewestFeature()
7316     Remember "0", feature
7317     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7320     doc.ClearSelection2 True
7321     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7322     Remember "1", feature
7323     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7326     doc.ClearSelection2 True
7327     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7328     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7329     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7338     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7339     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7341     doc.ClearSelection2 True
7342     StartSketch "XY", Nothing, 0.0#
7343     p = LocalPoint(0.0#, 0.0#, 0.0#)
7344     q = LocalPoint(0.1#, 0.06#, 0.0#)
7345     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7346     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7348     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7349     EndEntity
7350     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7351     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7352     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7354     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7356     doc.SketchManager.InsertSketch True
7357     Set feature = NewestFeature()
7358     Remember "0", feature
7359     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7362     doc.ClearSelection2 True
7363     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7364     Remember "1", feature
7365     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7368     doc.ClearSelection2 True
7369     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7370     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7371     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7380     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7383     doc.ClearSelection2 True
7384     StartSketch "XY", Nothing, 0.0#
7385     p = LocalPoint(0.0#, 0.0#, 0.0#)
7386     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
7401     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7404     doc.ClearSelection2 True
7405     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7406     Remember "1", feature
7407     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7410     doc.ClearSelection2 True
7411     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7412     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7413     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7423     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7426     doc.ClearSelection2 True
7427     StartSketch "XY", Nothing, 0.0#
7428     p = LocalPoint(0.0#, 0.0#, 0.0#)
7429     q = LocalPoint(0.1#, 0.06#, 0.0#)
7430     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7431     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7433     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7434     EndEntity
7435     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7436     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7437     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7439     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7441     doc.SketchManager.InsertSketch True
7442     Set feature = NewestFeature()
7443     Remember "0", feature
7444     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7447     doc.ClearSelection2 True
7448     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7449     Remember "1", feature
7450     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7453     doc.ClearSelection2 True
7454     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7455     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7456     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7457     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7467     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7468     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7470     doc.ClearSelection2 True
7471     StartSketch "XY", Nothing, 0.0#
7472     p = LocalPoint(0.0#, 0.0#, 0.0#)
7473     q = LocalPoint(0.1#, 0.06#, 0.0#)
7474     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7475     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7477     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7478     EndEntity
7479     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7480     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7481     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7483     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7485     doc.SketchManager.InsertSketch True
7486     Set feature = NewestFeature()
7487     Remember "0", feature
7488     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7491     doc.ClearSelection2 True
7492     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7493     Remember "1", feature
7494     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7497     doc.ClearSelection2 True
7498     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7499     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7500     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7501     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7510     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7513     doc.ClearSelection2 True
7514     StartSketch "XY", Nothing, 0.0#
7515     p = LocalPoint(0.0#, 0.0#, 0.0#)
7516     q = LocalPoint(0.1#, 0.06#, 0.0#)
7517     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7518     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7520     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7521     EndEntity
7522     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7523     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7524     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7526     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7528     doc.SketchManager.InsertSketch True
7529     Set feature = NewestFeature()
7530     Remember "0", feature
7531     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7534     doc.ClearSelection2 True
7535     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7536     Remember "1", feature
7537     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7538     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7540     doc.ClearSelection2 True
7541     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7542     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7543     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7556     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7559     doc.ClearSelection2 True
7560     StartSketch "XY", Nothing, 0.0#
7561     p = LocalPoint(0.0#, 0.0#, 0.0#)
7562     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
7576     Remember "0", feature
7577     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7580     doc.ClearSelection2 True
7581     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7582     Remember "1", feature
7583     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7586     doc.ClearSelection2 True
7587     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7588     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7589     Set flangeEdges(0) = segment
7590     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7591     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7592     Set flangeEdges(1) = segment
7593     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7594     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7595     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7596     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7605     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7608     doc.ClearSelection2 True
7609     StartSketch "XY", Nothing, 0.0#
7610     p = LocalPoint(0.0#, 0.0#, 0.0#)
7611     q = LocalPoint(0.1#, 0.06#, 0.0#)
7612     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7613     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7615     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7616     EndEntity
7617     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7618     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7619     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7621     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7623     doc.SketchManager.InsertSketch True
7624     Set feature = NewestFeature()
7625     Remember "0", feature
7626     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7629     doc.ClearSelection2 True
7630     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7631     Remember "1", feature
7632     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7633     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7635     doc.ClearSelection2 True
7636     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7637     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7638     Set flangeEdges(0) = segment
7639     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7640     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7641     Set flangeEdges(1) = segment
7642     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7643     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7644     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7645     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7654     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7657     doc.ClearSelection2 True
7658     StartSketch "XY", Nothing, 0.0#
7659     p = LocalPoint(0.0#, 0.0#, 0.0#)
7660     q = LocalPoint(0.1#, 0.06#, 0.0#)
7661     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7662     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7664     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7665     EndEntity
7666     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7667     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7668     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7670     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7672     doc.SketchManager.InsertSketch True
7673     Set feature = NewestFeature()
7674     Remember "0", feature
7675     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7678     doc.ClearSelection2 True
7679     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7680     Remember "1", feature
7681     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7684     doc.ClearSelection2 True
7685     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7686     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7687     Set flangeEdges(0) = segment
7688     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7689     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7690     Set flangeEdges(1) = segment
7691     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7692     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7693     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7694     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7703     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7706     doc.ClearSelection2 True
7707     StartSketch "XY", Nothing, 0.0#
7708     p = LocalPoint(0.0#, 0.0#, 0.0#)
7709     q = LocalPoint(0.1#, 0.06#, 0.0#)
7710     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7711     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7713     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7714     EndEntity
7715     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7716     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7717     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7719     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7721     doc.SketchManager.InsertSketch True
7722     Set feature = NewestFeature()
7723     Remember "0", feature
7724     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7727     doc.ClearSelection2 True
7728     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7729     Remember "1", feature
7730     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7733     doc.ClearSelection2 True
7734     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7735     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7736     Set flangeEdges(0) = segment
7737     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7738     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7739     Set flangeEdges(1) = segment
7740     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7741     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7742     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7743     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7752     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7755     doc.ClearSelection2 True
7756     StartSketch "XY", Nothing, 0.0#
7757     p = LocalPoint(0.0#, 0.0#, 0.0#)
7758     q = LocalPoint(0.1#, 0.06#, 0.0#)
7759     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7760     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7762     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7763     EndEntity
7764     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7765     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7766     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7768     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7770     doc.SketchManager.InsertSketch True
7771     Set feature = NewestFeature()
7772     Remember "0", feature
7773     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7776     doc.ClearSelection2 True
7777     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7778     Remember "1", feature
7779     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7782     doc.ClearSelection2 True
7783     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7784     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7785     Set flangeEdges(0) = segment
7786     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7787     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7788     Set flangeEdges(1) = segment
7789     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7790     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7791     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7792     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7801     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7804     doc.ClearSelection2 True
7805     StartSketch "XY", Nothing, 0.0#
7806     p = LocalPoint(0.0#, 0.0#, 0.0#)
7807     q = LocalPoint(0.1#, 0.06#, 0.0#)
7808     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7809     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7811     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7812     EndEntity
7813     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7814     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7815     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7817     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7819     doc.SketchManager.InsertSketch True
7820     Set feature = NewestFeature()
7821     Remember "0", feature
7822     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7825     doc.ClearSelection2 True
7826     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7827     Remember "1", feature
7828     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7829     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7831     doc.ClearSelection2 True
7832     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7833     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7834     Set flangeEdges(0) = segment
7835     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7836     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7837     Set flangeEdges(1) = segment
7838     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7839     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
7840     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7841     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7850     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7853     doc.ClearSelection2 True
7854     StartSketch "XY", Nothing, 0.0#
7855     p = LocalPoint(0.0#, 0.0#, 0.0#)
7856     q = LocalPoint(0.1#, 0.06#, 0.0#)
7857     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7858     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7860     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7861     EndEntity
7862     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7863     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7864     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7866     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7868     doc.SketchManager.InsertSketch True
7869     Set feature = NewestFeature()
7870     Remember "0", feature
7871     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7872     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7874     doc.ClearSelection2 True
7875     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7876     Remember "1", feature
7877     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7878     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7880     doc.ClearSelection2 True
7881     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7882     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7883     Remember "2", feature
7884     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7887     doc.ClearSelection2 True
7888     p = Array(0.05#, 0.06#, 0.022#)
7889     p(2) = FlangeTop(p(2), 2, 1)
7890     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
7891     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7900     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7903     doc.ClearSelection2 True
7904     StartSketch "XY", Nothing, 0.0#
7905     p = LocalPoint(0.0#, 0.0#, 0.0#)
7906     q = LocalPoint(0.1#, 0.06#, 0.0#)
7907     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7908     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7910     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7911     EndEntity
7912     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7913     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7914     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7916     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7918     doc.SketchManager.InsertSketch True
7919     Set feature = NewestFeature()
7920     Remember "0", feature
7921     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7922     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7924     doc.ClearSelection2 True
7925     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7926     Remember "1", feature
7927     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7930     doc.ClearSelection2 True
7931     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7932     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7933     Remember "2", feature
7934     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7937     doc.ClearSelection2 True
7938     p = Array(0.05#, 0.06#, 0.022#)
7939     p(2) = FlangeTop(p(2), 2, 1)
7940     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
7941     Remember "3", feature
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
7962     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7965     doc.ClearSelection2 True
7966     StartSketch "XY", Nothing, 0.0#
7967     p = LocalPoint(0.0#, 0.0#, 0.0#)
7968     q = LocalPoint(0.1#, 0.06#, 0.0#)
7969     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7970     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7972     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7973     EndEntity
7974     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7975     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7976     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7978     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7980     doc.SketchManager.InsertSketch True
7981     Set feature = NewestFeature()
7982     Remember "0", feature
7983     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7984     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7986     doc.ClearSelection2 True
7987     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7988     Remember "1", feature
7989     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7992     doc.ClearSelection2 True
7993     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7994     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7995     Remember "2", feature
7996     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7997     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7999     doc.ClearSelection2 True
8000     p = Array(0.05#, 0.06#, 0.022#)
8001     p(2) = FlangeTop(p(2), 2, 1)
8002     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8003     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8012     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8015     doc.ClearSelection2 True
8016     StartSketch "XY", Nothing, 0.0#
8017     p = LocalPoint(0.0#, 0.0#, 0.0#)
8018     q = LocalPoint(0.1#, 0.06#, 0.0#)
8019     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8020     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8022     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8023     EndEntity
8024     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8025     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8026     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8028     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8030     doc.SketchManager.InsertSketch True
8031     Set feature = NewestFeature()
8032     Remember "0", feature
8033     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8034     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8036     doc.ClearSelection2 True
8037     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8038     Remember "1", feature
8039     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8042     doc.ClearSelection2 True
8043     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8044     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8045     Remember "2", feature
8046     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8049     doc.ClearSelection2 True
8050     p = Array(0.05#, 0.06#, 0.022#)
8051     p(2) = FlangeTop(p(2), 2, 1)
8052     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8053     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8062     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8065     doc.ClearSelection2 True
8066     StartSketch "XY", Nothing, 0.0#
8067     p = LocalPoint(0.0#, 0.0#, 0.0#)
8068     q = LocalPoint(0.1#, 0.06#, 0.0#)
8069     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8070     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8072     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8073     EndEntity
8074     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8075     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8076     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8078     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8080     doc.SketchManager.InsertSketch True
8081     Set feature = NewestFeature()
8082     Remember "0", feature
8083     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8084     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8086     doc.ClearSelection2 True
8087     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8088     Remember "1", feature
8089     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8090     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8092     doc.ClearSelection2 True
8093     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8094     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8095     Set flangeEdges(0) = segment
8096     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8097     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8098     Set flangeEdges(1) = segment
8099     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8100     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8101     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8102     Remember "2", feature
8103     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8104     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8106     doc.ClearSelection2 True
8107     Set feature = FoldedFlatPattern()
8108     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8117     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8120     doc.ClearSelection2 True
8121     StartSketch "XY", Nothing, 0.0#
8122     p = LocalPoint(0.0#, 0.0#, 0.0#)
8123     q = LocalPoint(0.1#, 0.06#, 0.0#)
8124     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8125     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8127     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8128     EndEntity
8129     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8130     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8131     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8133     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8135     doc.SketchManager.InsertSketch True
8136     Set feature = NewestFeature()
8137     Remember "0", feature
8138     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8139     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8141     doc.ClearSelection2 True
8142     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8143     Remember "1", feature
8144     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8147     doc.ClearSelection2 True
8148     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8149     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8150     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8159     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8160     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8162     doc.ClearSelection2 True
8163     StartSketch "XY", Nothing, 0.0#
8164     p = LocalPoint(0.0#, 0.0#, 0.0#)
8165     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
8180     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8183     doc.ClearSelection2 True
8184     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8185     Remember "1", feature
8186     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8187     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8189     doc.ClearSelection2 True
8190     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8191     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8192     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8201     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8204     doc.ClearSelection2 True
8205     StartSketch "XY", Nothing, 0.0#
8206     p = LocalPoint(0.0#, 0.0#, 0.0#)
8207     q = LocalPoint(0.1#, 0.06#, 0.0#)
8208     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8209     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8211     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8212     EndEntity
8213     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8214     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8215     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8217     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8219     doc.SketchManager.InsertSketch True
8220     Set feature = NewestFeature()
8221     Remember "0", feature
8222     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8223     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8225     doc.ClearSelection2 True
8226     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8227     Remember "1", feature
8228     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8231     doc.ClearSelection2 True
8232     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8233     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8234     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8243     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8246     doc.ClearSelection2 True
8247     StartSketch "XY", Nothing, 0.0#
8248     p = LocalPoint(0.0#, 0.0#, 0.0#)
8249     q = LocalPoint(0.1#, 0.06#, 0.0#)
8250     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8251     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8253     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8254     EndEntity
8255     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8256     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8257     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8259     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8261     doc.SketchManager.InsertSketch True
8262     Set feature = NewestFeature()
8263     Remember "0", feature
8264     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8267     doc.ClearSelection2 True
8268     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8269     Remember "1", feature
8270     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8273     doc.ClearSelection2 True
8274     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8275     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8276     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8284     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8287     doc.ClearSelection2 True
8288     StartSketch "XY", Nothing, 0.0#
8289     p = LocalPoint(0.0#, 0.0#, 0.0#)
8290     q = LocalPoint(0.1#, 0.06#, 0.0#)
8291     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8292     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8294     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8295     EndEntity
8296     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8297     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8298     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8300     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8302     doc.SketchManager.InsertSketch True
8303     Set feature = NewestFeature()
8304     Remember "0", feature
8305     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8308     doc.ClearSelection2 True
8309     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8310     Remember "1", feature
8311     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8314     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8316     doc.ClearSelection2 True
8317     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8318     Set feature = BreakCornerFeature(0.003#)
8319     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8327     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8330     doc.ClearSelection2 True
8331     StartSketch "XY", Nothing, 0.0#
8332     p = LocalPoint(0.0#, 0.0#, 0.0#)
8333     q = LocalPoint(0.1#, 0.06#, 0.0#)
8334     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8335     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8337     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8338     EndEntity
8339     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8340     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8341     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8343     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8345     doc.SketchManager.InsertSketch True
8346     Set feature = NewestFeature()
8347     Remember "0", feature
8348     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8349     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8351     doc.ClearSelection2 True
8352     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8353     Remember "1", feature
8354     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8357     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8359     doc.ClearSelection2 True
8360     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8361     Set feature = BreakCornerFeature(0.005#)
8362     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8370     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8371     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8373     doc.ClearSelection2 True
8374     StartSketch "XY", Nothing, 0.0#
8375     p = LocalPoint(0.0#, 0.0#, 0.0#)
8376     q = LocalPoint(0.1#, 0.06#, 0.0#)
8377     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8378     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8380     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8381     EndEntity
8382     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8383     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8384     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8386     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8388     doc.SketchManager.InsertSketch True
8389     Set feature = NewestFeature()
8390     Remember "0", feature
8391     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8392     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8394     doc.ClearSelection2 True
8395     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8396     Remember "1", feature
8397     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8400     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8402     doc.ClearSelection2 True
8403     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8404     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8405     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8406     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8407     Set feature = BreakCornerFeature(0.003#)
8408     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8417     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8420     doc.ClearSelection2 True
8421     StartSketch "XY", Nothing, 0.0#
8422     p = LocalPoint(0.0#, 0.0#, 0.0#)
8423     q = LocalPoint(0.1#, 0.06#, 0.0#)
8424     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8425     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8427     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8428     EndEntity
8429     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8430     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8431     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8433     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8435     doc.SketchManager.InsertSketch True
8436     Set feature = NewestFeature()
8437     Remember "0", feature
8438     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8441     doc.ClearSelection2 True
8442     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8443     Remember "1", feature
8444     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8447     doc.ClearSelection2 True
8448     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8449     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8451     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8452     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8463     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8466     doc.ClearSelection2 True
8467     StartSketch "XY", Nothing, 0.0#
8468     p = LocalPoint(0.0#, 0.0#, 0.0#)
8469     q = LocalPoint(0.1#, 0.06#, 0.0#)
8470     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8471     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8473     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8474     EndEntity
8475     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8476     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8477     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8479     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8481     doc.SketchManager.InsertSketch True
8482     Set feature = NewestFeature()
8483     Remember "0", feature
8484     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8487     doc.ClearSelection2 True
8488     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8489     Remember "1", feature
8490     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8491     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8493     doc.ClearSelection2 True
8494     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8495     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8497     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8498     Remember "hole", feature
8499     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8502     doc.ClearSelection2 True
8503     Set axis1 = WorldAxis(1, 0, 0)
8504     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8506     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8508     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8510     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8511     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8513     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8515     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8516     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
8554     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8557     doc.ClearSelection2 True
8558     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8559     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8561     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8562     Remember "hole", feature
8563     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8564     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8566     doc.ClearSelection2 True
8567     Set axis1 = WorldAxis(1, 0, 0)
8568     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8570     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8572     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8574     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8575     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8577     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8579     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8580     Remember "pattern", feature
8581     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8584     doc.ClearSelection2 True
8585     Set feature = ReferencePlane("YZ", 0.05#)
8586     Remember "4", feature
8587     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8590     doc.ClearSelection2 True
8591     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8593     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8595     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8596     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8598     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8599     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8601     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8603     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8604     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8615     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8618     doc.ClearSelection2 True
8619     StartSketch "XY", Nothing, 0.0#
8620     p = LocalPoint(0.0#, 0.0#, 0.0#)
8621     q = LocalPoint(0.1#, 0.06#, 0.0#)
8622     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8623     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8625     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8626     EndEntity
8627     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8628     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8629     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8631     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8633     doc.SketchManager.InsertSketch True
8634     Set feature = NewestFeature()
8635     Remember "0", feature
8636     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8639     doc.ClearSelection2 True
8640     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8641     Remember "1", feature
8642     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8645     doc.ClearSelection2 True
8646     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8647     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8649     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8650     Remember "hole", feature
8651     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8652     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8654     doc.ClearSelection2 True
8655     Set axis1 = WorldAxis(1, 0, 0)
8656     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8658     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8660     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8662     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8663     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8665     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8667     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8668     Remember "pattern", feature
8669     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8672     doc.ClearSelection2 True
8673     Set feature = ReferencePlane("YZ", 0.05#)
8674     Remember "4", feature
8675     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8678     doc.ClearSelection2 True
8679     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8681     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8683     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8684     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8686     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8687     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8689     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8691     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8692     Remember "5", feature
8693     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8696     doc.ClearSelection2 True
8697     Set feature = FoldedFlatPattern()
8698     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8704     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8707     doc.ClearSelection2 True
8708     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8709     Set feature = InsertComponent("P01a", "block", transform, True)
8710     Remember "0", feature
8711     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8714     doc.ClearSelection2 True
8715     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8716     Set feature = InsertComponent("P02a", "ring", transform, False)
8717     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
8723     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8726     doc.ClearSelection2 True
8727     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8728     Set feature = InsertComponent("P01a", "block", transform, True)
8729     Remember "0", feature
8730     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8733     doc.ClearSelection2 True
8734     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8735     Set feature = InsertComponent("P02a", "ring", transform, False)
8736     Remember "1", feature
8737     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8738     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8740     doc.ClearSelection2 True
8741     Set feature = components("block")
8742     Ground feature, False
8743     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8749     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8752     doc.ClearSelection2 True
8753     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8754     Set feature = InsertComponent("P01a", "block", transform, True)
8755     Remember "0", feature
8756     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8759     doc.ClearSelection2 True
8760     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8761     Set feature = InsertComponent("P02a", "ring", transform, False)
8762     Remember "1", feature
8763     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8766     doc.ClearSelection2 True
8767     Set feature = components("ring")
8768     Ground feature, True
8769     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8775     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8778     doc.ClearSelection2 True
8779     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8780     Set feature = InsertComponent("P01a", "block", transform, True)
8781     Remember "0", feature
8782     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8785     doc.ClearSelection2 True
8786     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8787     Set feature = InsertComponent("P02a", "ring", transform, False)
8788     Remember "1", feature
8789     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8792     doc.ClearSelection2 True
8793     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8795     feature.Visible = 0
8796     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8802     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8803     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8805     doc.ClearSelection2 True
8806     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8807     Set feature = InsertComponent("P01a", "block", transform, True)
8808     Remember "0", feature
8809     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8810     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8812     doc.ClearSelection2 True
8813     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8814     Set feature = InsertComponent("P02a", "ring", transform, False)
8815     Remember "1", feature
8816     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8819     doc.ClearSelection2 True
8820     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
8822     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
8823     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
8829     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8830     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8832     doc.ClearSelection2 True
8833     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8834     Set feature = InsertComponent("P01a", "block", transform, True)
8835     Remember "0", feature
8836     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8837     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8839     doc.ClearSelection2 True
8840     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8841     Set feature = InsertComponent("P02a", "ring", transform, False)
8842     Remember "1", feature
8843     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8846     doc.ClearSelection2 True
8847     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8849     doc.ClearSelection2 True
8850     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8851     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8852     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8853     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
8859     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8862     doc.ClearSelection2 True
8863     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8864     Set feature = InsertComponent("P01a", "block", transform, True)
8865     Remember "0", feature
8866     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8869     doc.ClearSelection2 True
8870     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8871     Set feature = InsertComponent("P02a", "ring", transform, False)
8872     Remember "1", feature
8873     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8876     doc.ClearSelection2 True
8877     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8879     doc.ClearSelection2 True
8880     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8881     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8882     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8883     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
8889     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8892     doc.ClearSelection2 True
8893     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8894     Set feature = InsertComponent("P01a", "block", transform, True)
8895     Remember "0", feature
8896     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8899     doc.ClearSelection2 True
8900     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8901     Set feature = InsertComponent("P02a", "ring", transform, False)
8902     Remember "1", feature
8903     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8906     doc.ClearSelection2 True
8907     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8909     doc.ClearSelection2 True
8910     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8911     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8912     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8913     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
8919     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8922     doc.ClearSelection2 True
8923     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8924     Set feature = InsertComponent("P01a", "block", transform, True)
8925     Remember "0", feature
8926     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8927     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8929     doc.ClearSelection2 True
8930     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8931     Set feature = InsertComponent("P02a", "ring", transform, False)
8932     Remember "1", feature
8933     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8936     doc.ClearSelection2 True
8937     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8939     doc.ClearSelection2 True
8940     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8941     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8942     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8943     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
8949     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8952     doc.ClearSelection2 True
8953     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8954     Set feature = InsertComponent("P01a", "block", transform, True)
8955     Remember "0", feature
8956     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8959     doc.ClearSelection2 True
8960     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8961     Set feature = InsertComponent("P02a", "ring", transform, False)
8962     Remember "1", feature
8963     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8966     doc.ClearSelection2 True
8967     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8969     doc.ClearSelection2 True
8970     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8971     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8972     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
8973     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
8979     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8982     doc.ClearSelection2 True
8983     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8984     Set feature = InsertComponent("P01a", "block", transform, True)
8985     Remember "0", feature
8986     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8989     doc.ClearSelection2 True
8990     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8991     Set feature = InsertComponent("P02a", "ring", transform, False)
8992     Remember "1", feature
8993     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8996     doc.ClearSelection2 True
8997     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8999     doc.ClearSelection2 True
9000     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9001     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9002     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9003     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9009     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9012     doc.ClearSelection2 True
9013     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9014     Set feature = InsertComponent("P03a", "P03a", transform, True)
9015     Remember "0", feature
9016     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9019     doc.ClearSelection2 True
9020     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9021     Set feature = InsertComponent("P16a", "P16a", transform, False)
9022     Remember "1", feature
9023     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9024     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9026     doc.ClearSelection2 True
9027     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9029     doc.ClearSelection2 True
9030     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9031     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9032     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9033     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9035     doc.ClearSelection2 True
9036     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9037     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9038     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9039     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9045     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9048     doc.ClearSelection2 True
9049     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9050     Set feature = InsertComponent("P03a", "P03a", transform, True)
9051     Remember "0", feature
9052     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9055     doc.ClearSelection2 True
9056     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9057     Set feature = InsertComponent("P16a", "P16a", transform, False)
9058     Remember "1", feature
9059     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9062     doc.ClearSelection2 True
9063     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9065     doc.ClearSelection2 True
9066     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9067     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9068     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9069     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9071     doc.ClearSelection2 True
9072     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9073     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9074     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9075     Remember "2", feature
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
9087     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9090     doc.ClearSelection2 True
9091     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9092     Set feature = InsertComponent("P01a", "P01a", transform, True)
9093     Remember "0", feature
9094     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9097     doc.ClearSelection2 True
9098     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9099     Set feature = InsertComponent("P16a", "P16a", transform, False)
9100     Remember "1", feature
9101     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9104     doc.ClearSelection2 True
9105     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9106     tangentTry = 0
9107     tangentAlign = 1
9108     tangentLog = ""
9109     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9111         doc.ClearSelection2 True
9112         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9113         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9114         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9115         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9116         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9117         If tangentOk Then Exit Do
9118         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9119         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9121         doc.EditUndo2 1
9122         tangentAlign = 1 - tangentAlign
9123         tangentTry = tangentTry + 1
    Loop
9125     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9126     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9127     Remember "2", feature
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
9139     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9142     doc.ClearSelection2 True
9143     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9144     Set feature = InsertComponent("P01a", "P01a", transform, True)
9145     Remember "0", feature
9146     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9149     doc.ClearSelection2 True
9150     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9151     Set feature = InsertComponent("P16a", "P16a", transform, False)
9152     Remember "1", feature
9153     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9156     doc.ClearSelection2 True
9157     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9158     tangentTry = 0
9159     tangentAlign = 0
9160     tangentLog = ""
9161     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9163         doc.ClearSelection2 True
9164         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9165         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9166         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9167         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9168         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9169         If tangentOk Then Exit Do
9170         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9171         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9173         doc.EditUndo2 1
9174         tangentAlign = 1 - tangentAlign
9175         tangentTry = tangentTry + 1
    Loop
9177     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9178     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9179     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9188     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9191     doc.ClearSelection2 True
9192     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9193     Set feature = InsertComponent("P01a", "block", transform, True)
9194     Remember "0", feature
9195     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9198     doc.ClearSelection2 True
9199     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9200     Set feature = InsertComponent("P02a", "ring", transform, False)
9201     Remember "1", feature
9202     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9205     doc.ClearSelection2 True
9206     Set axis1 = WorldAxis(1, 0, 0)
9207     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9209     doc.ClearSelection2 True
9210     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9212     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9214     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9216     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9218     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9220     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9222     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9223     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9232     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9235     doc.ClearSelection2 True
9236     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9237     Set feature = InsertComponent("P01a", "block", transform, True)
9238     Remember "0", feature
9239     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9242     doc.ClearSelection2 True
9243     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9244     Set feature = InsertComponent("P02a", "ring", transform, False)
9245     Remember "1", feature
9246     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9249     doc.ClearSelection2 True
9250     Set axis1 = WorldAxis(1, 0, 0)
9251     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9253     doc.ClearSelection2 True
9254     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9256     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9258     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9260     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9262     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9264     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9266     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9267     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
9273     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9274     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9276     doc.ClearSelection2 True
9277     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9278     Set feature = InsertComponent("P01a", "block", transform, True)
9279     Remember "0", feature
9280     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9281     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9283     doc.ClearSelection2 True
9284     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9285     Set feature = InsertComponent("P02a", "ring", transform, False)
9286     Remember "1", feature
9287     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9290     doc.ClearSelection2 True
9291     AddConfigurationState "second", Array("ring"), "master"
9292     Set feature = lastFeature
9293     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9299     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9302     doc.ClearSelection2 True
9303     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9304     Set feature = InsertComponent("P01a", "block", transform, True)
9305     Remember "0", feature
9306     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9309     doc.ClearSelection2 True
9310     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9311     Set feature = InsertComponent("P02a", "ring", transform, False)
9312     Remember "1", feature
9313     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9316     doc.ClearSelection2 True
9317     AddConfigurationState "second", Array("ring"), "second"
9318     Set feature = lastFeature
9319     Remember "2", feature
End Sub

Private Sub Build93()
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
9339     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9342     doc.ClearSelection2 True
9343     AddDisplayStateState "View1", Array("ring"), "Default"
9344     Set feature = lastFeature
9345     Remember "2", feature
End Sub

Private Sub Build94()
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
9365     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9368     doc.ClearSelection2 True
9369     AddDisplayStateState "View1", Array("ring"), "View1"
9370     Set feature = lastFeature
9371     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9378     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9381     doc.ClearSelection2 True
9382     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9383     Set feature = InsertComponent("P01a", "block", transform, True)
9384     Remember "0", feature
9385     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9388     doc.ClearSelection2 True
9389     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9390     Set feature = InsertComponent("P02a", "ring", transform, False)
9391     Remember "1", feature
9392     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9395     doc.ClearSelection2 True
9396     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9398     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9400     doc.GraphicsRedraw2
9401     Set feature = lastFeature
9402     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9409     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9412     doc.ClearSelection2 True
9413     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9414     Set feature = InsertComponent("P01a", "block", transform, True)
9415     Remember "0", feature
9416     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9417     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9419     doc.ClearSelection2 True
9420     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9421     Set feature = InsertComponent("P02a", "ring", transform, False)
9422     Remember "1", feature
9423     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9426     doc.ClearSelection2 True
9427     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9429     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9431     doc.GraphicsRedraw2
9432     Set feature = lastFeature
9433     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9440     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9443     doc.ClearSelection2 True
9444     StartSketch "XZ", Nothing, 0.0#
9445     p = LocalPoint(0.0#, 0.0#, 0.0#)
9446     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9447     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9449     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9450     EndEntity
9451     Require segment, "Sketch entity creation failed"
9452     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9454     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9456     doc.SketchManager.InsertSketch True
9457     Set feature = NewestFeature()
9458     Remember "axis_circle", feature
9459     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9462     doc.ClearSelection2 True
9463     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9464     Remember "curve", feature
9465     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9466     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9468     doc.ClearSelection2 True
9469     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9470     Remember "profile_plane", feature
9471     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9474     doc.ClearSelection2 True
9475     StartSketchOnFeature Ref("profile_plane")
9476     p = LocalPoint(0.01#, 0.0#, 0.0#)
9477     ProfileCentre p
9478     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9479     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9481     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9482     EndEntity
9483     Require segment, "Sketch entity creation failed"
9484     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9485     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9487     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9489     doc.SketchManager.InsertSketch True
9490     Set feature = NewestFeature()
9491     Remember "profile", feature
9492     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9493     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9495     doc.ClearSelection2 True
9496     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9498     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9499     Set feature = Ref("curve")
9500     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9502     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9503     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9510     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9513     doc.ClearSelection2 True
9514     StartSketch "XZ", Nothing, 0.0#
9515     p = LocalPoint(0.0#, 0.0#, 0.0#)
9516     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9517     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9519     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9520     EndEntity
9521     Require segment, "Sketch entity creation failed"
9522     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9524     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9526     doc.SketchManager.InsertSketch True
9527     Set feature = NewestFeature()
9528     Remember "axis_circle", feature
9529     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9530     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9532     doc.ClearSelection2 True
9533     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9534     Remember "curve", feature
9535     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9538     doc.ClearSelection2 True
9539     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9540     Remember "profile_plane", feature
9541     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9542     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9544     doc.ClearSelection2 True
9545     StartSketchOnFeature Ref("profile_plane")
9546     p = LocalPoint(0.01#, 0.0#, 0.0#)
9547     ProfileCentre p
9548     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9549     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9551     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9552     EndEntity
9553     Require segment, "Sketch entity creation failed"
9554     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9555     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9557     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9559     doc.SketchManager.InsertSketch True
9560     Set feature = NewestFeature()
9561     Remember "profile", feature
9562     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9565     doc.ClearSelection2 True
9566     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9568     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9569     Set feature = Ref("curve")
9570     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9572     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9573     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9580     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9583     doc.ClearSelection2 True
9584     StartSketch "XZ", Nothing, 0.0#
9585     p = LocalPoint(0.0#, 0.0#, 0.0#)
9586     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9587     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9589     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9590     EndEntity
9591     Require segment, "Sketch entity creation failed"
9592     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9594     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9596     doc.SketchManager.InsertSketch True
9597     Set feature = NewestFeature()
9598     Remember "axis_circle", feature
9599     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9600     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9602     doc.ClearSelection2 True
9603     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9604     Remember "curve", feature
9605     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9608     doc.ClearSelection2 True
9609     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9610     Remember "profile_plane", feature
9611     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9614     doc.ClearSelection2 True
9615     StartSketchOnFeature Ref("profile_plane")
9616     p = LocalPoint(0.01#, 0.0#, 0.0#)
9617     ProfileCentre p
9618     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9619     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9621     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9622     EndEntity
9623     Require segment, "Sketch entity creation failed"
9624     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9625     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9627     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9629     doc.SketchManager.InsertSketch True
9630     Set feature = NewestFeature()
9631     Remember "profile", feature
9632     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9633     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9635     doc.ClearSelection2 True
9636     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9638     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9639     Set feature = Ref("curve")
9640     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9642     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9643     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9650     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9653     doc.ClearSelection2 True
9654     StartSketch "XZ", Nothing, 0.0#
9655     p = LocalPoint(0.0#, 0.0#, 0.0#)
9656     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9657     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9659     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9660     EndEntity
9661     Require segment, "Sketch entity creation failed"
9662     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9664     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9666     doc.SketchManager.InsertSketch True
9667     Set feature = NewestFeature()
9668     Remember "axis_circle", feature
9669     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9672     doc.ClearSelection2 True
9673     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9674     Remember "curve", feature
9675     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9678     doc.ClearSelection2 True
9679     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9680     Remember "profile_plane", feature
9681     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9684     doc.ClearSelection2 True
9685     StartSketchOnFeature Ref("profile_plane")
9686     p = LocalPoint(0.01#, 0.0#, 0.0#)
9687     ProfileCentre p
9688     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9689     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9691     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9692     EndEntity
9693     Require segment, "Sketch entity creation failed"
9694     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9695     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9697     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9699     doc.SketchManager.InsertSketch True
9700     Set feature = NewestFeature()
9701     Remember "profile", feature
9702     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9705     doc.ClearSelection2 True
9706     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9708     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9709     Set feature = Ref("curve")
9710     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9712     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9713     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9720     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9721     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9723     doc.ClearSelection2 True
9724     StartSketch "XZ", Nothing, 0.0#
9725     p = LocalPoint(0.0#, 0.0#, 0.0#)
9726     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9727     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9729     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9730     EndEntity
9731     Require segment, "Sketch entity creation failed"
9732     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9734     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9736     doc.SketchManager.InsertSketch True
9737     Set feature = NewestFeature()
9738     Remember "axis_circle", feature
9739     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9740     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9742     doc.ClearSelection2 True
9743     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9744     Remember "curve", feature
9745     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9748     doc.ClearSelection2 True
9749     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9750     Remember "profile_plane", feature
9751     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9754     doc.ClearSelection2 True
9755     StartSketchOnFeature Ref("profile_plane")
9756     p = LocalPoint(0.01#, 0.0#, 0.0#)
9757     ProfileCentre p
9758     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9759     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9761     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9762     EndEntity
9763     Require segment, "Sketch entity creation failed"
9764     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9765     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9767     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9769     doc.SketchManager.InsertSketch True
9770     Set feature = NewestFeature()
9771     Remember "profile", feature
9772     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9775     doc.ClearSelection2 True
9776     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9778     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9779     Set feature = Ref("curve")
9780     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9782     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9783     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9790     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9791     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9793     doc.ClearSelection2 True
9794     StartSketch "XZ", Nothing, 0.0#
9795     p = LocalPoint(0.0#, 0.0#, 0.0#)
9796     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9797     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9799     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9800     EndEntity
9801     Require segment, "Sketch entity creation failed"
9802     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9804     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9806     doc.SketchManager.InsertSketch True
9807     Set feature = NewestFeature()
9808     Remember "axis_circle", feature
9809     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9810     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9812     doc.ClearSelection2 True
9813     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9814     Remember "curve", feature
9815     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9818     doc.ClearSelection2 True
9819     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9820     Remember "profile_plane", feature
9821     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9824     doc.ClearSelection2 True
9825     StartSketchOnFeature Ref("profile_plane")
9826     p = LocalPoint(0.01#, 0.0#, 0.0#)
9827     ProfileCentre p
9828     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9829     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9831     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9832     EndEntity
9833     Require segment, "Sketch entity creation failed"
9834     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9835     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9837     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9839     doc.SketchManager.InsertSketch True
9840     Set feature = NewestFeature()
9841     Remember "profile", feature
9842     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9845     doc.ClearSelection2 True
9846     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9848     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9849     Set feature = Ref("curve")
9850     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9852     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9853     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9860     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9863     doc.ClearSelection2 True
9864     StartSketch "XZ", Nothing, 0.0#
9865     p = LocalPoint(0.0#, 0.0#, 0.0#)
9866     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9867     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9869     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9870     EndEntity
9871     Require segment, "Sketch entity creation failed"
9872     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9874     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9876     doc.SketchManager.InsertSketch True
9877     Set feature = NewestFeature()
9878     Remember "axis_circle", feature
9879     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
9880     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9882     doc.ClearSelection2 True
9883     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9884     Remember "curve", feature
9885     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9888     doc.ClearSelection2 True
9889     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9890     Remember "profile_plane", feature
9891     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9892     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9894     doc.ClearSelection2 True
9895     StartSketchOnFeature Ref("profile_plane")
9896     p = LocalPoint(0.01#, 0.0#, 0.0#)
9897     ProfileCentre p
9898     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9899     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9901     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9902     EndEntity
9903     Require segment, "Sketch entity creation failed"
9904     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9905     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9907     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9909     doc.SketchManager.InsertSketch True
9910     Set feature = NewestFeature()
9911     Remember "profile", feature
9912     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9913     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9915     doc.ClearSelection2 True
9916     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9918     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9919     Set feature = Ref("curve")
9920     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9922     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9923     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9930     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9933     doc.ClearSelection2 True
9934     StartSketch "XZ", Nothing, 0.0#
9935     p = LocalPoint(0.0#, 0.0#, 0.0#)
9936     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9937     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9939     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9940     EndEntity
9941     Require segment, "Sketch entity creation failed"
9942     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9944     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9946     doc.SketchManager.InsertSketch True
9947     Set feature = NewestFeature()
9948     Remember "axis_circle", feature
9949     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9952     doc.ClearSelection2 True
9953     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
9954     Remember "curve", feature
9955     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9956     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9958     doc.ClearSelection2 True
9959     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9960     Remember "profile_plane", feature
9961     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9964     doc.ClearSelection2 True
9965     StartSketchOnFeature Ref("profile_plane")
9966     p = LocalPoint(0.01#, 0.0#, 0.0#)
9967     ProfileCentre p
9968     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9969     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9971     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9972     EndEntity
9973     Require segment, "Sketch entity creation failed"
9974     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9975     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9977     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9979     doc.SketchManager.InsertSketch True
9980     Set feature = NewestFeature()
9981     Remember "profile", feature
9982     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9985     doc.ClearSelection2 True
9986     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9988     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9989     Set feature = Ref("curve")
9990     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9992     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9993     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10002     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10003     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10005     doc.ClearSelection2 True
10006     StartSketch "XZ", Nothing, 0.0#
10007     p = LocalPoint(0.0#, 0.0#, 0.0#)
10008     q = LocalPoint(0.04#, 0.0#, 0.0#)
10009     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10010     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10012     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10013     EndEntity
10014     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10016     segment.ConstructionGeometry = False
10017     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10018     p = LocalPoint(0.04#, 0.0#, 0.0#)
10019     q = LocalPoint(0.04#, 0.0#, 0.005#)
10020     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10021     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10023     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10024     EndEntity
10025     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10027     segment.ConstructionGeometry = False
10028     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10029     p = LocalPoint(0.04#, 0.0#, 0.005#)
10030     q = LocalPoint(0.005#, 0.0#, 0.005#)
10031     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10032     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10034     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10035     EndEntity
10036     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10038     segment.ConstructionGeometry = False
10039     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10040     p = LocalPoint(0.005#, 0.0#, 0.005#)
10041     q = LocalPoint(0.005#, 0.0#, 0.03#)
10042     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10043     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10045     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10046     EndEntity
10047     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10049     segment.ConstructionGeometry = False
10050     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10051     p = LocalPoint(0.005#, 0.0#, 0.03#)
10052     q = LocalPoint(0.0#, 0.0#, 0.03#)
10053     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10054     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10056     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10057     EndEntity
10058     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10060     segment.ConstructionGeometry = False
10061     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10062     p = LocalPoint(0.0#, 0.0#, 0.03#)
10063     q = LocalPoint(0.0#, 0.0#, 0.0#)
10064     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10065     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10067     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10068     EndEntity
10069     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10071     segment.ConstructionGeometry = False
10072     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10074     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10076     doc.SketchManager.InsertSketch True
10077     Set feature = NewestFeature()
10078     Remember "0", feature
10079     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10080     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10082     doc.ClearSelection2 True
10083     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10085     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10087     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10088     Remember "1", feature
10089     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10090     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10092     doc.ClearSelection2 True
10093     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10094     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10096     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10097     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10102     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10105     doc.ClearSelection2 True
10106     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10107     Set feature = doc
10108     Remember "0", feature
End Sub
