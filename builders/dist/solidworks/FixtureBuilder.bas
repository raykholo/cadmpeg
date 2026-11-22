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
2511     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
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
2524     If reliefType = swCornerTearRelief Then Exit Sub
    stepLabel = currentIdentity & ": SlotLength"
2526     If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Object, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long, readback As String
2536     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2538     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2540     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2541     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2543     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2545     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2546     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2550         RecordMitigation "corner-relief-body-scope", True, True
2551         bodyList = SolidBodies()
2552         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2553         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2555         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2557         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2558         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2559         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2560         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2562         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2563         If reliefError = swCornerReliefError_InvalidBody Then
2564             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2566             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2567             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2569             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2571         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2573     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2574     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2575     For index = LBound(corners) To UBound(corners)
2576         Set cornerItem = corners(index)
2577         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2579             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
2581             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
2583             cornerItem.SlotWidth = sizeValue
        End If
    Next index
    ' Round 9 probe candidates for the read-back (field, 34.4.0: GetCornerAtIndex with a Variant holder died with Err 13, type mismatch):
    ' the holder declared As Object, the size read from the corner objects CollectAllCorners returned, or no read-back at all.
2588     readback = probeCandidate
2589     If Len(readback) = 0 Then readback = "getcorner-as-object"
2590     callInputs = callInputs & " readback=" & readback
2591     If readback = "getcorner-as-object" Then
2592         For index = 0 To UBound(corners) - LBound(corners)
2593             Set holder = Nothing
    stepLabel = currentIdentity & ": GetCornerAtIndex"
2595             reliefError = cornerData.GetCornerAtIndex(index, holder)
2596             If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2597             Set cornerItem = holder
2598             CheckCornerSize cornerItem, index, reliefType, sizeValue
        Next index
    ElseIf readback = "collected-corners-readback" Then
2601         For index = LBound(corners) To UBound(corners)
2602             Set cornerItem = corners(index)
2603             CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
        Next index
    End If
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2607     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2608     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2609     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2619     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2621     b = edge.GetEndVertex().GetPoint()
2622     length = PointDistance(a, b)
2623     If kind = "width" Then
2624         If PointDistance(corner, b) < 0.000000001 Then
2625             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2627             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2629         startAt = firstValue: endAt = firstValue + secondValue
    Else
2631         k = 0
2632         For i = 1 To 2
2633             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2635         If b(k) < a(k) Then
2636             swap = a: a = b: b = swap
        End If
2638         startAt = firstValue: endAt = length - secondValue
    End If
2640     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2641     For i = 0 To 2
2642         unit(i) = (b(i) - a(i)) / length
2643         startPoint(i) = a(i) + unit(i) * startAt
2644         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2646     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2653     first = LBound(matrix)
2654     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2655     length = Sqr(du * du + dv * dv)
2656     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2657     nu = -dv / length: nv = du / length
2658     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2659     If component * side < 0 Then
2660         nu = -nu: nv = -nv: component = -component
    End If
2662     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2663     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The side of the hem is information, not a verdict: a hem rolls over the edge, so the + extreme along the hem axis rises
    ' by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse values). The one thing that does prove a wrong
    ' fold: a hem requested toward + the axis that left that extreme alone.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
2673     candidate = probeCandidate
2674     If Len(candidate) = 0 Then candidate = "reverse-false"
2675     reverseSide = (Right$(candidate, 12) = "reverse-true")
2676     before = MeasuredExtreme(hemAxis, 1)
2677     target(0) = x: target(1) = y: target(2) = z
2678     If Left$(candidate, 15) = "edge-other-face" Then
2679         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2682     doc.ClearSelection2 True
2683     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2684     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2686     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2687     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2689     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2690     after = MeasuredExtreme(hemAxis, 1)
2691     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-")
2692     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side (information): " & noteText & "; " & callInputs
2693     If hemSide > 0 And Not (after > before + 0.001) Then Err.Raise 5, , "Hem requested toward + the axis did not raise the " & Mid$("XYZ", hemAxis + 1, 1) & "+ extreme (" & noteText & "): " & callInputs
2694     probeNote = noteText
2695     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2700     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2701     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2702         RecordMitigation "hem-edge-at-flange-top", False, True
2703         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2708     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2718     matrix = view.ModelToViewTransform.ArrayData
2719     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2720     first = LBound(matrix)
2721     For i = 0 To 5
2722         ones = 0
2723         zeros = 0
2724         For j = 0 To 2
2725             If i < 3 Then
2726                 value = CDbl(matrix(first + 3 * i + j))
            Else
2728                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2730             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2731             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2733         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2735     For i = 0 To 2
2736         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2743     first = LBound(matrix)
2744     For j = 0 To 2
2745         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2747     For i = 0 To 2
2748         For j = 0 To 2
2749             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2752     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2756     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2764     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2769     For i = 0 To 2
2770         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2772     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2778     stored = record(key)
2779     If convert = 0 Then
2780         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2782         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2793     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2795     matrix = view.ModelToViewTransform.ArrayData
2796     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2798     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2799     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2800     Set found = New Collection
2801     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2803         Set curve = entity.GetCurve()
2804         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2806             If curve.IsLine() Then
2807                 Set record = CreateObject("Scripting.Dictionary")
2808                 record("kind") = "line"
2809                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2811                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2813                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2815                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2818                 parameters = curve.CircleParams
2819                 Set record = CreateObject("Scripting.Dictionary")
2820                 record("kind") = "circle"
2821                 Set record("entity") = entity
2822                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2824                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2829     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2830     chosen = -1
2831     For convert = 0 To 1
2832         ok = True
2833         For Each record In found
2834             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2835             If record("kind") = "line" Then
2836                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2839         If ok Then
2840             chosen = convert
2841             Exit For
        End If
    Next convert
2844     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2845     spaceName = IIf(chosen = 0, "model", "view")
2846     For Each record In found
2847         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2848         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2850     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2856     For Each record In records
2857         If record("kind") = "line" Then
2858             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2859                 Set PlanSingle = record
2860                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2869     For Each record In records
2870         If record("kind") = "circle" Then
2871             If NearFlat(record("a"), point) Then
2872                 Set PlanReference = record
2873                 Exit Function
            End If
        End If
    Next record
2877     For Each record In records
2878         If record("kind") = "line" Then
2879             a = record("a")
2880             b = record("b")
2881             runX = b(0) - a(0)
2882             runY = b(1) - a(1)
2883             size = Sqr(runX * runX + runY * runY)
2884             If size > 0.000000001 Then
2885                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2886                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2887                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2888                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2889                         Set PlanReference = record
2890                         Exit Function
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
2902     dx = second(0) - first(0)
2903     dy = second(1) - first(1)
2904     length = Sqr(dx * dx + dy * dy)
2905     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2906     Set lineRecord = PlanSingle(records, first, second)
2907     If Not lineRecord Is Nothing Then
2908         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2910         DimensionPlan.Add lineRecord
2911         Exit Function
    End If
2913     Set one = PlanReference(records, first, dx / length, dy / length)
2914     Set two = PlanReference(records, second, dx / length, dy / length)
2915     If one Is Nothing Or two Is Nothing Then Exit Function
2916     If one Is two Then Exit Function
2917     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2919     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2921     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2925     On Error GoTo Failed
2926     Pick entity, appendSelection, 0
2927     TryPick = True
2928     Exit Function
Failed:
2930     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2937     doc.ClearSelection2 True
2938     If source Is Nothing Then
2939         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2941         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2944         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2946         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2948         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2950     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2952     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2954     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2955         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2957         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2959         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2961         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2962         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2964     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2970     For Each record In plan
2971         If Len(kinds) > 0 Then kinds = kinds & "+"
2972         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
2975     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
2977     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2979     doc.ClearSelection2 True
2980     Set pickView = view
2981     i = 0
2982     For Each record In plan
2983         If Not TryPick(record("entity"), i > 0) Then
2984             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
2986             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2987             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2989         i = i + 1
    Next record
2991     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2993     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
2995     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
2997     Set display = doc.AddDimension2(textX, textY, 0#)
2998     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3000     Set dimensionValue = display.GetDimension2(0)
3001     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3003     measured = dimensionValue.SystemValue / 0.001
3004     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3006     doc.ClearSelection2 True
3007     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3013     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3015     Set view = drawingInterface.GetFirstView()
3016     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3018         Set display = view.GetFirstDisplayDimension5()
3019         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3021             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3022             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3024             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3026             If seen.Exists(key) Then
3027                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3030                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3033             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3036         Set view = view.GetNextView()
    Loop
3038     For i = LBound(expected) To UBound(expected)
3039         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3041         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3042         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3044             seen.Remove key
        Else
3046             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3050     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3051     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3062     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3064     Set sheetObject = drawingInterface.GetCurrentSheet()
3065     Require sheetObject, "The new drawing has no current sheet"
3066     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3068     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3069     labels = Array("base", "vertical", "beside")
3070     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3071     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3072     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3073     For k = 0 To 2
3074         Set activeView = views(k)
3075         axes(k) = ViewDrop(activeView)
3076         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3078         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3080     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3081     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3082     ReDim expected(UBound(dims))
3083     For index = 0 To UBound(dims)
3084         dimensionItem = dims(index)
3085         expected(index) = CDbl(dimensionItem(0))
3086         chosenView = -1
3087         For k = 0 To 2
3088             If Not cacheDone(k) Then
3089                 Set activeView = views(k)
3090                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3091                 cacheDone(k) = True
            End If
3093             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3094             If Not plan Is Nothing Then
3095                 chosenView = k
3096                 Exit For
            End If
        Next k
3099         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3100         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3102         outline = activeView.GetOutline()
3103         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3104         text = ""
    stepLabel = currentIdentity & ": Count"
3106         For k = 0 To plan.Count - 1
3107             If k > 0 Then text = text & " + "
3108             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3111         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3113     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3120     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3122     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3123     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3125     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3126     If Err.Number = 0 Then SaveFile path
3127     failureNumber = Err.Number
3128     failure = Err.Description
3129     failingStep = stepLabel
3130     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3132     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3133     stepLabel = failingStep
3134     On Error GoTo 0
3135     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3136     stepLabel = currentIdentity & ": DXF file check"
3137     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3139     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3141     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3143     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3148     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3149     Set BreakCornerFeature = NewestFeature()
3150     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3152     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3158     Set FoldedFlatPattern = FindFeature("FlatPattern")
3159     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3161     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3162     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3163     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3175     along = distance: across = distance * Tan(angle)
3176     If wantFlipped Then
3177         wanted = across: other = along
    Else
3179         wanted = along: other = across
    End If
3181     flipBit = wantFlipped
3182     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3184         doc.ClearSelection2 True
3185         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3186         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3188         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3189         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3190         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3192         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3193         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3194         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3195         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3196         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3198         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3200         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3202         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3203         flipBit = Not flipBit
    Next attempt
3205     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3206     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3213     RecordMitigation "fillet3-variable-doc-example", True, True
3214     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3216     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3218         doc.ClearSelection2 True
3219         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3222     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3223     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3234     RecordMitigation "fillet-variable-featuredata", True, True
3235     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3236     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3237     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3239     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3241     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3242     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3244     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3245     Set edgeArray(0) = edge
3246     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3248     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3250     count = filletData.FilletItemsCount
3251     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3253         RecordMitigation "fillet-variable-access-selections", True, True
3254         firstCount = count
3255         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3256         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3258         accessed = filletData.AccessSelections(doc, Nothing)
3259         failureNumber = Err.Number
3260         failure = Err.Description
3261         Err.Clear
3262         On Error GoTo 0
3263         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3267             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3268             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3270         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3272         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3274         count = filletData.FilletItemsCount
3275         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3277             If accessed Then filletData.ReleaseSelectionAccess
3278             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3280         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3283     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3285     Set ends(1) = edge.GetEndVertex()
3286     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3288         Set filletItem = filletData.GetFilletItemAtIndex(index)
3289         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3290         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3292         point = filletItem.GetPoint()
3293         failure = Err.Description
3294         If Err.Number <> 0 Then point = Empty
3295         Err.Clear
3296         On Error GoTo 0
3297         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3298         matched = -1
3299         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3301             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3303         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3304         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3305         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3307         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3310     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3312     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3313     If VariableFilletFeatureData Is Nothing Then
3314         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3316         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
3321     If value Then
3322         YesNo = "True"
    Else
3324         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3333     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3335     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3337     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3338     If selected Or after = before + 1 Then
3339         If Not selected Then
3340             RecordMitigation "feature-select2-false-but-selected", True, True
3341             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3343         Exit Sub
    End If
3345     If Len(byNameType) > 0 Then
3346         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3348         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3350         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3351             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3352             Exit Sub
        End If
    End If
3355     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Sub SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3361     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3362     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3364         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3366         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3368         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3369         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3370         If grew = 1 Then
3371             If i > 0 Then
3372                 RecordMitigation "start-point-select-type", True, True
3373                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3375             Exit Sub
        End If
    Next i
3378     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Sub

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3384     If candidate Is Nothing Then
3385         Set made = NewestFeature()
    Else
3387         Set made = candidate
    End If
3389     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3391     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3393     shown = made.Name
3394     For Each piece In Split(LCase$(wanted), "|")
3395         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3397     If shown = beforeName Or Not found Then
3398         stepLabel = currentIdentity & ": " & apiName
3399         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3401     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3406     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3408     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3412     If returned Then Exit Sub
3413     RecordMitigation "variable-helix-call-returned-false", False, True
3414     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3422     Set helixData = helix.GetDefinition()
3423     If helixData Is Nothing Then
3424         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3425         Exit Sub
    End If
3427     pitchCount = "n/a"
3428     If wantVariable Then
3429         pitchCount = "unreadable"
3430         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3432         pitchCount = CStr(helixData.PitchCount)
3433         If Err.Number <> 0 Then pitchCount = "unreadable"
3434         Err.Clear
3435         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3438     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3440     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3445     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3446     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3448         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3450     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3452         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3454     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3456         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3458     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3459     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3466     doc.ClearSelection2 True
3467     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3468     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3470     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3471     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3472     HelixReadBack made, expected, label, False
3473     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Defined by pitch and revolution; every later
    ' region's Height argument carries its cumulative revolutions.
    Dim beforeName As String, candidate As Object, made As Object, i As Long
    stepLabel = currentIdentity & ": ClearSelection2"
3481     doc.ClearSelection2 True
3482     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3483     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3485     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, swHelixDefinedBy_PitchAndRevolution, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3487     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3488     For i = 1 To (UBound(regions) + 1) \ 3 - 1
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3490         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(regions(3 * i), regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3493     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3494     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3495     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3496     Set BuildVariableHelix = made
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve (mark 0) and coincident with its start point (mark 1).
    Dim beforeName As String, made As Object, summary As String
    stepLabel = currentIdentity & ": ClearSelection2"
3503     doc.ClearSelection2 True
3504     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3505     SelectStartPoint x, y, z
3506     summary = SelectionSummary()
3507     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3509     Set made = doc.FeatureManager.InsertRefPlane(swRefPlaneReferenceConstraint_Perpendicular, 0#, swRefPlaneReferenceConstraint_Coincident, 0#, 0, 0#)
3510     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3511     Set PlaneNormalToCurve = made
End Function

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3517     doc.ClearSelection2 True
3518     sketchPlane = "on_plane"
3519     Require planeFeature, "Profile plane was not built"
3520     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3522     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3524     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3529     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3530     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3531     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3538     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3540     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3542     Set centrePoint = circleSegment.GetCenterPoint2()
3543     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3545     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3547     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3549     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3551     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3553     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3554     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3556     doc.SketchAddConstraints "sgATPIERCE"
3557     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3558     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3560     doc.ClearSelection2 True
3561     Exit Sub
Skipped:
3563     reason = Err.Description
3564     On Error Resume Next
3565     RecordMitigation "pierce-relation-skipped", True, True
3566     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3567     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3569     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3573     Select Case index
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
3685     Select Case index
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
3797     Select Case index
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
3809     Select Case index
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
3921     checkFailures = ""
3922     checkReport = ""
3923     Select Case index
        Case 0
3925             ExpectVolume 6000.0#
3926             ExpectBound 0, -1, -10.0#
3927             ExpectBound 1, -1, -15.0#
3928             ExpectBound 2, -1, 0.0#
3929             ExpectBound 0, 1, 10.0#
3930             ExpectBound 1, 1, 15.0#
3931             ExpectBound 2, 1, 10.0#
        Case 1
3933             ExpectVolume 7200.0#
3934             ExpectBound 0, -1, -10.0#
3935             ExpectBound 1, -1, -15.0#
3936             ExpectBound 2, -1, 0.0#
3937             ExpectBound 0, 1, 10.0#
3938             ExpectBound 1, 1, 15.0#
3939             ExpectBound 2, 1, 12.0#
        Case 2
3941             ExpectVolume 62831.85#
3942             ExpectBound 0, -1, -30.0#
3943             ExpectBound 1, -1, -30.0#
3944             ExpectBound 2, -1, 0.0#
3945             ExpectBound 0, 1, 30.0#
3946             ExpectBound 1, 1, 30.0#
3947             ExpectBound 2, 1, 40.0#
        Case 3
3949             ExpectVolume 47123.89#
3950             ExpectBound 2, -1, 0.0#
3951             ExpectBound 2, 1, 40.0#
        Case 4
3953             ExpectVolume 5803.65#
3954             ExpectBound 0, -1, -10.0#
3955             ExpectBound 1, -1, -15.0#
3956             ExpectBound 2, -1, 0.0#
3957             ExpectBound 0, 1, 10.0#
3958             ExpectBound 1, 1, 15.0#
3959             ExpectBound 2, 1, 10.0#
        Case 5
3961             ExpectVolume 5671.7#
3962             ExpectBound 0, -1, -10.0#
3963             ExpectBound 1, -1, -15.0#
3964             ExpectBound 2, -1, 0.0#
3965             ExpectBound 0, 1, 10.0#
3966             ExpectBound 1, 1, 15.0#
3967             ExpectBound 2, 1, 10.0#
        Case 6
3969             ExpectVolume 5991.42#
3970             ExpectBound 0, -1, -10.0#
3971             ExpectBound 1, -1, -15.0#
3972             ExpectBound 2, -1, 0.0#
3973             ExpectBound 0, 1, 10.0#
3974             ExpectBound 1, 1, 15.0#
3975             ExpectBound 2, 1, 10.0#
        Case 7
3977             ExpectVolume 5980.69#
3978             ExpectBound 0, -1, -10.0#
3979             ExpectBound 1, -1, -15.0#
3980             ExpectBound 2, -1, 0.0#
3981             ExpectBound 0, 1, 10.0#
3982             ExpectBound 1, 1, 15.0#
3983             ExpectBound 2, 1, 10.0#
        Case 8
3985             ExpectVolume 5982.83#
3986             ExpectBound 0, -1, -10.0#
3987             ExpectBound 1, -1, -15.0#
3988             ExpectBound 2, -1, 0.0#
3989             ExpectBound 0, 1, 10.0#
3990             ExpectBound 1, 1, 15.0#
3991             ExpectBound 2, 1, 10.0#
        Case 9
3993             ExpectBound 0, -1, -10.0#
3994             ExpectBound 1, -1, -15.0#
3995             ExpectBound 2, -1, 0.0#
3996             ExpectBound 0, 1, 10.0#
3997             ExpectBound 1, 1, 15.0#
3998             ExpectBound 2, 1, 10.0#
        Case 10
4000             ExpectBound 0, -1, -10.0#
4001             ExpectBound 1, -1, -15.0#
4002             ExpectBound 2, -1, 0.0#
4003             ExpectBound 0, 1, 10.0#
4004             ExpectBound 1, 1, 15.0#
4005             ExpectBound 2, 1, 10.0#
        Case 11
4007             ExpectVolume 5990.0#
4008             ExpectBound 0, -1, -10.0#
4009             ExpectBound 1, -1, -15.0#
4010             ExpectBound 2, -1, 0.0#
4011             ExpectBound 0, 1, 10.0#
4012             ExpectBound 1, 1, 15.0#
4013             ExpectBound 2, 1, 10.0#
        Case 12
4015             ExpectVolume 5977.5#
4016             ExpectBound 0, -1, -10.0#
4017             ExpectBound 1, -1, -15.0#
4018             ExpectBound 2, -1, 0.0#
4019             ExpectBound 0, 1, 10.0#
4020             ExpectBound 1, 1, 15.0#
4021             ExpectBound 2, 1, 10.0#
        Case 13
4023             ExpectVolume 5980.0#
4024             ExpectBound 0, -1, -10.0#
4025             ExpectBound 1, -1, -15.0#
4026             ExpectBound 2, -1, 0.0#
4027             ExpectBound 0, 1, 10.0#
4028             ExpectBound 1, 1, 15.0#
4029             ExpectBound 2, 1, 10.0#
        Case 14
4031             ExpectVolume 5980.0#
4032             ExpectBound 0, -1, -10.0#
4033             ExpectBound 1, -1, -15.0#
4034             ExpectBound 2, -1, 0.0#
4035             ExpectBound 0, 1, 10.0#
4036             ExpectBound 1, 1, 15.0#
4037             ExpectBound 2, 1, 10.0#
        Case 15
4039             ExpectVolume 5976.91#
4040             ExpectBound 0, -1, -10.0#
4041             ExpectBound 1, -1, -15.0#
4042             ExpectBound 2, -1, 0.0#
4043             ExpectBound 0, 1, 10.0#
4044             ExpectBound 1, 1, 15.0#
4045             ExpectBound 2, 1, 10.0#
        Case 16
4047             ExpectVolume 5976.91#
4048             ExpectBound 0, -1, -10.0#
4049             ExpectBound 1, -1, -15.0#
4050             ExpectBound 2, -1, 0.0#
4051             ExpectBound 0, 1, 10.0#
4052             ExpectBound 1, 1, 15.0#
4053             ExpectBound 2, 1, 10.0#
        Case 17
4055             ExpectVolume 2098.5#
4056             ExpectBound 0, -1, -10.0#
4057             ExpectBound 1, -1, -15.0#
4058             ExpectBound 2, -1, 0.0#
4059             ExpectBound 0, 1, 10.0#
4060             ExpectBound 1, 1, 15.0#
4061             ExpectBound 2, 1, 10.0#
        Case 18
4063             ExpectVolume 2672.0#
4064             ExpectBound 0, -1, -10.0#
4065             ExpectBound 1, -1, -15.0#
4066             ExpectBound 2, -1, 0.0#
4067             ExpectBound 0, 1, 10.0#
4068             ExpectBound 1, 1, 15.0#
4069             ExpectBound 2, 1, 10.0#
        Case 19
4071             ExpectVolume 11623.01#
4072             ExpectBound 0, -1, 0.0#
4073             ExpectBound 1, -1, 0.0#
4074             ExpectBound 2, -1, 0.0#
4075             ExpectBound 0, 1, 60.0#
4076             ExpectBound 1, 1, 40.0#
4077             ExpectBound 2, 1, 5.0#
        Case 20
4079             ExpectVolume 11497.35#
4080             ExpectBound 0, -1, 0.0#
4081             ExpectBound 1, -1, 0.0#
4082             ExpectBound 2, -1, 0.0#
4083             ExpectBound 0, 1, 60.0#
4084             ExpectBound 1, 1, 40.0#
4085             ExpectBound 2, 1, 5.0#
        Case 21
4087             ExpectVolume 13288.94#
4088             ExpectBound 0, -1, -30.0#
4089             ExpectBound 1, -1, -30.0#
4090             ExpectBound 2, -1, 0.0#
4091             ExpectBound 0, 1, 30.0#
4092             ExpectBound 1, 1, 30.0#
4093             ExpectBound 2, 1, 5.0#
        Case 22
4095             ExpectVolume 13006.19#
4096             ExpectBound 0, -1, -30.0#
4097             ExpectBound 1, -1, -30.0#
4098             ExpectBound 2, -1, 0.0#
4099             ExpectBound 0, 1, 30.0#
4100             ExpectBound 1, 1, 30.0#
4101             ExpectBound 2, 1, 5.0#
        Case 23
4103             ExpectVolume 6250.0#
4104             ExpectBound 0, -1, -10.0#
4105             ExpectBound 1, -1, -20.0#
4106             ExpectBound 2, -1, 0.0#
4107             ExpectBound 0, 1, 10.0#
4108             ExpectBound 1, 1, 20.0#
4109             ExpectBound 2, 1, 10.0#
        Case 24
4111             ExpectVolume 6300.0#
4112             ExpectBound 0, -1, -10.0#
4113             ExpectBound 1, -1, -20.0#
4114             ExpectBound 2, -1, 0.0#
4115             ExpectBound 0, 1, 10.0#
4116             ExpectBound 1, 1, 20.0#
4117             ExpectBound 2, 1, 10.0#
        Case 25
4119             ExpectVolume 825.71#
        Case 26
4121             ExpectVolume 1290.17#
        Case 27
4123             ExpectBound 0, -1, -10.0#
4124             ExpectBound 1, -1, -10.0#
4125             ExpectBound 2, -1, 0.0#
4126             ExpectBound 0, 1, 10.0#
4127             ExpectBound 1, 1, 10.0#
4128             ExpectBound 2, 1, 30.0#
        Case 28
4130             ExpectBound 0, -1, -10.0#
4131             ExpectBound 1, -1, -10.0#
4132             ExpectBound 2, -1, 0.0#
4133             ExpectBound 0, 1, 10.0#
4134             ExpectBound 1, 1, 10.0#
4135             ExpectBound 2, 1, 40.0#
        Case 29
4137             ExpectVolume 6000.0#
4138             ExpectSize 0, 20.0#
4139             ExpectSize 1, 30.0#
4140             ExpectSize 2, 10.0#
        Case 30
4142             ExpectVolume 9375.0#
4143             ExpectSize 0, 25.0#
4144             ExpectSize 1, 30.0#
4145             ExpectSize 2, 12.5#
        Case 31
4147             ExpectVolume 392.7#
4148             ExpectBound 0, -1, -5.0#
4149             ExpectBound 1, -1, -5.0#
4150             ExpectBound 2, -1, 15.0#
4151             ExpectBound 0, 1, 5.0#
4152             ExpectBound 1, 1, 5.0#
4153             ExpectBound 2, 1, 20.0#
        Case 32
4155             ExpectVolume 392.7#
4156             ExpectBound 0, -1, -5.0#
4157             ExpectBound 1, -1, -5.0#
4158             ExpectBound 2, -1, 20.0#
4159             ExpectBound 0, 1, 5.0#
4160             ExpectBound 1, 1, 5.0#
4161             ExpectBound 2, 1, 25.0#
        Case 33
4163             ExpectVolume 299.43#
        Case 34
4165             ExpectVolume 318.09#
        Case 35
4167             ExpectVolume 6000.0#
4168             ExpectBound 0, -1, -10.0#
4169             ExpectBound 1, -1, -15.0#
4170             ExpectBound 2, -1, 0.0#
4171             ExpectBound 0, 1, 10.0#
4172             ExpectBound 1, 1, 15.0#
4173             ExpectBound 2, 1, 10.0#
        Case 36
4175             ExpectVolume 6000.0#
4176             ExpectBound 0, -1, -10.0#
4177             ExpectBound 1, -1, -15.0#
4178             ExpectBound 2, -1, 0.0#
4179             ExpectBound 0, 1, 10.0#
4180             ExpectBound 1, 1, 15.0#
4181             ExpectBound 2, 1, 10.0#
        Case 37
4183             ExpectVolume 392.7#
4184             ExpectSize 0, 5.0#
4185             ExpectSize 1, 5.0#
4186             ExpectSize 2, 20.0#
        Case 38
4188             ExpectVolume 12000.0#
4189             ExpectBound 0, -1, 0.0#
4190             ExpectBound 1, -1, 0.0#
4191             ExpectBound 2, -1, 0.0#
4192             ExpectBound 0, 1, 100.0#
4193             ExpectBound 1, 1, 60.0#
4194             ExpectBound 2, 1, 2.0#
4195             ExpectSheet "bend_radius", 1.0#
4196             ExpectSheet "k_factor", 0.44#
4197             ExpectSheet "thickness", 2.0#
        Case 39
4199             ExpectVolume 15000.0#
4200             ExpectBound 0, -1, 0.0#
4201             ExpectBound 1, -1, 0.0#
4202             ExpectBound 2, -1, 0.0#
4203             ExpectBound 0, 1, 100.0#
4204             ExpectBound 1, 1, 60.0#
4205             ExpectBound 2, 1, 2.5#
4206             ExpectSheet "bend_radius", 1.0#
4207             ExpectSheet "k_factor", 0.44#
4208             ExpectSheet "thickness", 2.5#
        Case 40
4210             ExpectVolume 15428.32#
4211             ExpectBound 0, -1, 0.0#
4212             ExpectBound 1, -1, 0.0#
4213             ExpectBound 2, -1, 0.0#
4214             ExpectBound 0, 1, 100.0#
4215             ExpectBound 2, 1, 20.0#
4216             ExpectSheet "bend_radius", 1.0#
4217             ExpectSheet "k_factor", 0.44#
4218             ExpectSheet "thickness", 2.0#
        Case 41
4220             ExpectVolume 16428.32#
4221             ExpectBound 0, -1, 0.0#
4222             ExpectBound 1, -1, 0.0#
4223             ExpectBound 2, -1, 0.0#
4224             ExpectBound 0, 1, 100.0#
4225             ExpectBound 2, 1, 25.0#
4226             ExpectSheet "bend_radius", 1.0#
4227             ExpectSheet "k_factor", 0.44#
4228             ExpectSheet "thickness", 2.0#
        Case 42
4230             ExpectSheet "bend_radius", 1.0#
4231             ExpectSheet "k_factor", 0.44#
4232             ExpectSheet "thickness", 2.0#
        Case 43
4234             ExpectSheet "bend_radius", 1.0#
4235             ExpectSheet "k_factor", 0.44#
4236             ExpectSheet "thickness", 2.0#
        Case 44
4238             ExpectSheet "bend_radius", 1.0#
4239             ExpectSheet "k_factor", 0.44#
4240             ExpectSheet "thickness", 2.0#
        Case 45
4242             ExpectBound 0, -1, 0.0#
4243             ExpectBound 1, -1, 0.0#
4244             ExpectBound 2, -1, 0.0#
4245             ExpectBound 0, 1, 100.0#
4246             ExpectBound 2, 1, 20.0#
4247             ExpectSheet "bend_radius", 1.0#
4248             ExpectSheet "k_factor", 0.44#
4249             ExpectSheet "thickness", 2.0#
        Case 46
4251             ExpectBound 0, -1, 0.0#
4252             ExpectBound 1, -1, 0.0#
4253             ExpectBound 2, -1, 0.0#
4254             ExpectBound 0, 1, 100.0#
4255             ExpectBound 2, 1, 20.0#
4256             ExpectSheet "bend_radius", 1.0#
4257             ExpectSheet "k_factor", 0.44#
4258             ExpectSheet "thickness", 2.0#
        Case 47
4260             ExpectVolume 15428.32#
4261             ExpectBound 0, -1, 0.0#
4262             ExpectBound 1, -1, 0.0#
4263             ExpectBound 2, -1, 0.0#
4264             ExpectBound 0, 1, 100.0#
4265             ExpectBound 2, 1, 20.0#
4266             ExpectSheet "bend_radius", 1.0#
4267             ExpectSheet "k_factor", 0.44#
4268             ExpectSheet "thickness", 2.0#
        Case 49
4270             ExpectBound 0, -1, 0.0#
4271             ExpectBound 1, -1, 0.0#
4272             ExpectBound 2, -1, 0.0#
4273             ExpectBound 2, 1, 20.0#
4274             ExpectSheet "bend_radius", 1.0#
4275             ExpectSheet "k_factor", 0.44#
4276             ExpectSheet "thickness", 2.0#
        Case 50
4278             ExpectBound 0, -1, 0.0#
4279             ExpectBound 1, -1, 0.0#
4280             ExpectBound 2, -1, 0.0#
4281             ExpectBound 2, 1, 20.0#
4282             ExpectSheet "bend_radius", 1.0#
4283             ExpectSheet "k_factor", 0.44#
4284             ExpectSheet "thickness", 2.0#
        Case 51
4286             ExpectBound 0, -1, 0.0#
4287             ExpectBound 1, -1, 0.0#
4288             ExpectBound 2, -1, 0.0#
4289             ExpectBound 2, 1, 20.0#
4290             ExpectSheet "bend_radius", 1.0#
4291             ExpectSheet "k_factor", 0.44#
4292             ExpectSheet "thickness", 2.0#
        Case 52
4294             ExpectBound 0, -1, 0.0#
4295             ExpectBound 1, -1, 0.0#
4296             ExpectBound 2, -1, 0.0#
4297             ExpectBound 2, 1, 20.0#
4298             ExpectSheet "bend_radius", 1.0#
4299             ExpectSheet "k_factor", 0.44#
4300             ExpectSheet "thickness", 2.0#
        Case 53
4302             ExpectBound 0, -1, 0.0#
4303             ExpectBound 1, -1, 0.0#
4304             ExpectBound 2, -1, 0.0#
4305             ExpectBound 2, 1, 20.0#
4306             ExpectSheet "bend_radius", 1.0#
4307             ExpectSheet "k_factor", 0.44#
4308             ExpectSheet "thickness", 2.0#
        Case 54
4310             ExpectBound 0, -1, 0.0#
4311             ExpectBound 1, -1, 0.0#
4312             ExpectBound 2, -1, 0.0#
4313             ExpectBound 2, 1, 20.0#
4314             ExpectSheet "bend_radius", 1.0#
4315             ExpectSheet "k_factor", 0.44#
4316             ExpectSheet "thickness", 2.0#
        Case 55
4318             ExpectVolume 16970.8#
4319             ExpectSheet "bend_radius", 1.0#
4320             ExpectSheet "k_factor", 0.44#
4321             ExpectSheet "thickness", 2.0#
        Case 56
4323             ExpectVolume 17027.88#
4324             ExpectSheet "bend_radius", 1.0#
4325             ExpectSheet "k_factor", 0.44#
4326             ExpectSheet "thickness", 2.0#
        Case 60
4328             ExpectVolume 16970.8#
4329             ExpectSheet "bend_radius", 1.0#
4330             ExpectSheet "k_factor", 0.44#
4331             ExpectSheet "thickness", 2.0#
        Case 61
4333             ExpectSheet "bend_radius", 1.0#
4334             ExpectSheet "k_factor", 0.44#
4335             ExpectSheet "thickness", 2.0#
        Case 62
4337             ExpectBound 0, -1, 0.0#
4338             ExpectBound 1, -1, 0.0#
4339             ExpectBound 2, -1, 0.0#
4340             ExpectBound 2, 1, 20.0#
4341             ExpectSheet "bend_radius", 1.0#
4342             ExpectSheet "k_factor", 0.44#
4343             ExpectSheet "thickness", 2.0#
        Case 63
4345             ExpectVolume 15428.32#
4346             ExpectSheet "bend_radius", 1.0#
4347             ExpectSheet "k_factor", 0.44#
4348             ExpectSheet "thickness", 2.0#
        Case 64
4350             ExpectVolume 15428.32#
4351             ExpectSheet "bend_radius", 1.0#
4352             ExpectSheet "k_factor", 0.44#
4353             ExpectSheet "thickness", 2.0#
        Case 65
4355             ExpectVolume 15428.32#
4356             ExpectSheet "bend_radius", 1.0#
4357             ExpectSheet "k_factor", 0.44#
4358             ExpectSheet "thickness", 2.0#
        Case 66
4360             ExpectVolume 15428.32#
4361             ExpectSheet "bend_radius", 1.0#
4362             ExpectSheet "k_factor", 0.44#
4363             ExpectSheet "thickness", 2.0#
        Case 67
4365             ExpectVolume 11996.14#
4366             ExpectBound 0, -1, 0.0#
4367             ExpectBound 1, -1, 0.0#
4368             ExpectBound 2, -1, 0.0#
4369             ExpectBound 0, 1, 100.0#
4370             ExpectBound 1, 1, 60.0#
4371             ExpectBound 2, 1, 2.0#
4372             ExpectSheet "bend_radius", 1.0#
4373             ExpectSheet "k_factor", 0.44#
4374             ExpectSheet "thickness", 2.0#
        Case 68
4376             ExpectVolume 11989.27#
4377             ExpectBound 0, -1, 0.0#
4378             ExpectBound 1, -1, 0.0#
4379             ExpectBound 2, -1, 0.0#
4380             ExpectBound 0, 1, 100.0#
4381             ExpectBound 1, 1, 60.0#
4382             ExpectBound 2, 1, 2.0#
4383             ExpectSheet "bend_radius", 1.0#
4384             ExpectSheet "k_factor", 0.44#
4385             ExpectSheet "thickness", 2.0#
        Case 69
4387             ExpectVolume 11984.55#
4388             ExpectBound 0, -1, 0.0#
4389             ExpectBound 1, -1, 0.0#
4390             ExpectBound 2, -1, 0.0#
4391             ExpectBound 0, 1, 100.0#
4392             ExpectBound 1, 1, 60.0#
4393             ExpectBound 2, 1, 2.0#
4394             ExpectSheet "bend_radius", 1.0#
4395             ExpectSheet "k_factor", 0.44#
4396             ExpectSheet "thickness", 2.0#
        Case 70
4398             ExpectVolume 11943.45#
4399             ExpectBound 0, -1, 0.0#
4400             ExpectBound 1, -1, 0.0#
4401             ExpectBound 2, -1, 0.0#
4402             ExpectBound 0, 1, 100.0#
4403             ExpectBound 1, 1, 60.0#
4404             ExpectBound 2, 1, 2.0#
4405             ExpectSheet "bend_radius", 1.0#
4406             ExpectSheet "k_factor", 0.44#
4407             ExpectSheet "thickness", 2.0#
        Case 71
4409             ExpectVolume 11830.35#
4410             ExpectBound 0, -1, 0.0#
4411             ExpectBound 1, -1, 0.0#
4412             ExpectBound 2, -1, 0.0#
4413             ExpectBound 0, 1, 100.0#
4414             ExpectBound 1, 1, 60.0#
4415             ExpectBound 2, 1, 2.0#
4416             ExpectSheet "bend_radius", 1.0#
4417             ExpectSheet "k_factor", 0.44#
4418             ExpectSheet "thickness", 2.0#
        Case 72
4420             ExpectVolume 11660.71#
4421             ExpectBound 0, -1, 0.0#
4422             ExpectBound 1, -1, 0.0#
4423             ExpectBound 2, -1, 0.0#
4424             ExpectBound 0, 1, 100.0#
4425             ExpectBound 1, 1, 60.0#
4426             ExpectBound 2, 1, 2.0#
4427             ExpectSheet "bend_radius", 1.0#
4428             ExpectSheet "k_factor", 0.44#
4429             ExpectSheet "thickness", 2.0#
        Case 73
4431             ExpectVolume 11660.71#
4432             ExpectBound 0, -1, 0.0#
4433             ExpectBound 1, -1, 0.0#
4434             ExpectBound 2, -1, 0.0#
4435             ExpectBound 0, 1, 100.0#
4436             ExpectBound 1, 1, 60.0#
4437             ExpectBound 2, 1, 2.0#
4438             ExpectSheet "bend_radius", 1.0#
4439             ExpectSheet "k_factor", 0.44#
4440             ExpectSheet "thickness", 2.0#
        Case 97
4442             ExpectVolume 792.06#
4443             ExpectBound 0, -1, -11.0#
4444             ExpectBound 1, -1, -0.997#
4445             ExpectBound 2, -1, -11.0#
4446             ExpectBound 0, 1, 11.0#
4447             ExpectBound 1, 1, 20.997#
4448             ExpectBound 2, 1, 11.0#
        Case 98
4450             ExpectVolume 792.06#
4451             ExpectBound 0, -1, -11.0#
4452             ExpectBound 1, -1, -20.997#
4453             ExpectBound 2, -1, -11.0#
4454             ExpectBound 0, 1, 11.0#
4455             ExpectBound 1, 1, 0.997#
4456             ExpectBound 2, 1, 11.0#
        Case 99
4458             ExpectVolume 792.06#
4459             ExpectBound 0, -1, -11.0#
4460             ExpectBound 1, -1, -0.997#
4461             ExpectBound 2, -1, -11.0#
4462             ExpectBound 0, 1, 11.0#
4463             ExpectBound 1, 1, 20.997#
4464             ExpectBound 2, 1, 11.0#
        Case 100
4466             ExpectVolume 792.06#
4467             ExpectBound 0, -1, -11.0#
4468             ExpectBound 1, -1, -0.997#
4469             ExpectBound 2, -1, -11.0#
4470             ExpectBound 0, 1, 11.0#
4471             ExpectBound 1, 1, 20.997#
4472             ExpectBound 2, 1, 11.0#
        Case 101
4474             ExpectVolume 792.06#
4475             ExpectBound 0, -1, -11.0#
4476             ExpectBound 1, -1, -0.997#
4477             ExpectBound 2, -1, -11.0#
4478             ExpectBound 0, 1, 11.0#
4479             ExpectBound 1, 1, 20.997#
4480             ExpectBound 2, 1, 11.0#
        Case 102
4482             ExpectVolume 1580.51#
4483             ExpectBound 1, -1, -1.0#
4484             ExpectBound 1, 1, 1.0#
4485             ExpectSize 0, 59.512#
4486             ExpectSize 1, 2.0#
4487             ExpectSize 2, 57.023#
        Case 103
4489             ExpectBound 1, -1, -0.997#
4490             ExpectBound 1, 1, 20.998#
4491             ExpectSize 0, 28.612#
4492             ExpectSize 1, 21.995#
4493             ExpectSize 2, 28.173#
        Case 104
4495             ExpectBound 0, -1, -11.0#
4496             ExpectBound 1, -1, -0.997#
4497             ExpectBound 2, -1, -11.0#
4498             ExpectBound 0, 1, 11.0#
4499             ExpectBound 2, 1, 11.0#
        Case 105
4501             ExpectVolume 9608.63#
4502             ExpectBound 0, -1, 0.0#
4503             ExpectBound 1, -1, 0.0#
4504             ExpectBound 2, -1, 0.0#
4505             ExpectBound 0, 1, 40.0#
4506             ExpectBound 1, 1, 30.0#
4507             ExpectBound 2, 1, 30.0#
    End Select
4509     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
4513     Select Case index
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
4530     Select Case index
        Case 49
4532             If number = 1 Then CandidateName = "getcorner-as-object"
4533             If number = 2 Then CandidateName = "collected-corners-readback"
4534             If number = 3 Then CandidateName = "no-readback"
        Case 50
4536             If number = 1 Then CandidateName = "getcorner-as-object"
4537             If number = 2 Then CandidateName = "collected-corners-readback"
4538             If number = 3 Then CandidateName = "no-readback"
        Case 51
4540             If number = 1 Then CandidateName = "getcorner-as-object"
4541             If number = 2 Then CandidateName = "collected-corners-readback"
4542             If number = 3 Then CandidateName = "no-readback"
        Case 52
4544             If number = 1 Then CandidateName = "getcorner-as-object"
4545             If number = 2 Then CandidateName = "collected-corners-readback"
4546             If number = 3 Then CandidateName = "no-readback"
        Case 53
4548             If number = 1 Then CandidateName = "getcorner-as-object"
4549             If number = 2 Then CandidateName = "collected-corners-readback"
4550             If number = 3 Then CandidateName = "no-readback"
        Case 54
4552             If number = 1 Then CandidateName = "getcorner-as-object"
4553             If number = 2 Then CandidateName = "collected-corners-readback"
4554             If number = 3 Then CandidateName = "no-readback"
        Case 55
4556             If number = 1 Then CandidateName = "reverse-false"
4557             If number = 2 Then CandidateName = "reverse-true"
4558             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4559             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
4561             If number = 1 Then CandidateName = "reverse-false"
4562             If number = 2 Then CandidateName = "reverse-true"
4563             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4564             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
4566             If number = 1 Then CandidateName = "reverse-false"
4567             If number = 2 Then CandidateName = "reverse-true"
4568             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4569             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
4571             If number = 1 Then CandidateName = "reverse-false"
4572             If number = 2 Then CandidateName = "reverse-true"
4573             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4574             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
4576             If number = 1 Then CandidateName = "getcorner-as-object"
4577             If number = 2 Then CandidateName = "collected-corners-readback"
4578             If number = 3 Then CandidateName = "no-readback"
        Case 86
4580             If number = 1 Then CandidateName = "edge-distance-align1"
4581             If number = 2 Then CandidateName = "edge-distance-align2"
4582             If number = 3 Then CandidateName = "face-distance-align1"
4583             If number = 4 Then CandidateName = "face-distance-align2"
4584             If number = 5 Then CandidateName = "face-distance-flip"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
4589     Select Case index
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
4701     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4705     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4711     Select Case index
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
4787             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4788             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
4790             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4791             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
4793             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4794             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
4796             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4797             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
4799             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4800             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
4802             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4803             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
4805             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4806             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
4808             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4809             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
4811             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4812             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
4814             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4815             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
4817             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4818             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
4820             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4821             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
4823             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4824             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
4826             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4827             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
4829             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4830             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
4832             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4833             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
4835             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4836             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
4838             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4839             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
4841             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4842             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
4844             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4845             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
4847             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4848             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
4850             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4851             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
4853             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4854             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
4865             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
4870     Select Case index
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
4903     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4906     doc.ClearSelection2 True
4907     StartSketch "XY", Nothing, 0.0#
4908     p = LocalPoint(0.0#, 0.0#, 0.0#)
4909     q = p
4910     p(0) = p(0) - 0.01#
4911     p(1) = p(1) - 0.015#
4912     q(0) = q(0) + 0.01#
4913     q(1) = q(1) + 0.015#
4914     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4915     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4917     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4918     EndEntity
4919     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4920     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4921     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4923     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4925     doc.SketchManager.InsertSketch True
4926     Set feature = NewestFeature()
4927     Remember "0", feature
4928     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4931     doc.ClearSelection2 True
4932     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4934     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4936     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4937     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4945     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4948     doc.ClearSelection2 True
4949     StartSketch "XY", Nothing, 0.0#
4950     p = LocalPoint(0.0#, 0.0#, 0.0#)
4951     q = p
4952     p(0) = p(0) - 0.01#
4953     p(1) = p(1) - 0.015#
4954     q(0) = q(0) + 0.01#
4955     q(1) = q(1) + 0.015#
4956     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4957     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4959     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4960     EndEntity
4961     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4962     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4963     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4965     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4967     doc.SketchManager.InsertSketch True
4968     Set feature = NewestFeature()
4969     Remember "0", feature
4970     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4973     doc.ClearSelection2 True
4974     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4976     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4978     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4979     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4988     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4991     doc.ClearSelection2 True
4992     StartSketch "XZ", Nothing, 0.0#
4993     p = LocalPoint(0.02#, 0.0#, 0.0#)
4994     q = LocalPoint(0.03#, 0.0#, 0.04#)
4995     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4996     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4998     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4999     EndEntity
5000     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5001     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5002     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5004     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5006     doc.SketchManager.InsertSketch True
5007     Set feature = NewestFeature()
5008     Remember "0", feature
5009     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5012     doc.ClearSelection2 True
5013     Set feature = Ref("last")
5014     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5016     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5018     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5020     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5022     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5023     Remember "1", feature
End Sub

Private Sub Build3()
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
5053     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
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
5066     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5067     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5076     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5079     doc.ClearSelection2 True
5080     StartSketch "XY", Nothing, 0.0#
5081     p = LocalPoint(0.0#, 0.0#, 0.0#)
5082     q = p
5083     p(0) = p(0) - 0.01#
5084     p(1) = p(1) - 0.015#
5085     q(0) = q(0) + 0.01#
5086     q(1) = q(1) + 0.015#
5087     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5088     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5090     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5091     EndEntity
5092     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5093     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5094     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5096     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5098     doc.SketchManager.InsertSketch True
5099     Set feature = NewestFeature()
5100     Remember "0", feature
5101     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5104     doc.ClearSelection2 True
5105     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5107     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5109     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5110     Remember "1", feature
5111     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5112     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5114     doc.ClearSelection2 True
5115     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5116     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5118     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5119     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5128     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5131     doc.ClearSelection2 True
5132     StartSketch "XY", Nothing, 0.0#
5133     p = LocalPoint(0.0#, 0.0#, 0.0#)
5134     q = p
5135     p(0) = p(0) - 0.01#
5136     p(1) = p(1) - 0.015#
5137     q(0) = q(0) + 0.01#
5138     q(1) = q(1) + 0.015#
5139     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5140     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5142     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5143     EndEntity
5144     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5145     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5146     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5148     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5150     doc.SketchManager.InsertSketch True
5151     Set feature = NewestFeature()
5152     Remember "0", feature
5153     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5156     doc.ClearSelection2 True
5157     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5159     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5161     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5162     Remember "1", feature
5163     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5166     doc.ClearSelection2 True
5167     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5168     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5170     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5171     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5179     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5182     doc.ClearSelection2 True
5183     StartSketch "XY", Nothing, 0.0#
5184     p = LocalPoint(0.0#, 0.0#, 0.0#)
5185     q = p
5186     p(0) = p(0) - 0.01#
5187     p(1) = p(1) - 0.015#
5188     q(0) = q(0) + 0.01#
5189     q(1) = q(1) + 0.015#
5190     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5191     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5193     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5194     EndEntity
5195     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5196     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5197     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5199     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5201     doc.SketchManager.InsertSketch True
5202     Set feature = NewestFeature()
5203     Remember "0", feature
5204     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5207     doc.ClearSelection2 True
5208     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5210     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5212     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5213     Remember "1", feature
5214     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5215     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5217     doc.ClearSelection2 True
5218     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5220     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5221     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5222     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5230     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5233     doc.ClearSelection2 True
5234     StartSketch "XY", Nothing, 0.0#
5235     p = LocalPoint(0.0#, 0.0#, 0.0#)
5236     q = p
5237     p(0) = p(0) - 0.01#
5238     p(1) = p(1) - 0.015#
5239     q(0) = q(0) + 0.01#
5240     q(1) = q(1) + 0.015#
5241     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5242     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5244     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5245     EndEntity
5246     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5247     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5248     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5250     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5252     doc.SketchManager.InsertSketch True
5253     Set feature = NewestFeature()
5254     Remember "0", feature
5255     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5258     doc.ClearSelection2 True
5259     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5261     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5263     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5264     Remember "1", feature
5265     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5268     doc.ClearSelection2 True
5269     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5271     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5272     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5273     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5281     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5284     doc.ClearSelection2 True
5285     StartSketch "XY", Nothing, 0.0#
5286     p = LocalPoint(0.0#, 0.0#, 0.0#)
5287     q = p
5288     p(0) = p(0) - 0.01#
5289     p(1) = p(1) - 0.015#
5290     q(0) = q(0) + 0.01#
5291     q(1) = q(1) + 0.015#
5292     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5293     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5295     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5296     EndEntity
5297     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5298     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5299     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5301     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5303     doc.SketchManager.InsertSketch True
5304     Set feature = NewestFeature()
5305     Remember "0", feature
5306     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5309     doc.ClearSelection2 True
5310     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5312     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5314     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5315     Remember "1", feature
5316     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5319     doc.ClearSelection2 True
5320     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5321     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5323     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5324     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5325     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5335     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5338     doc.ClearSelection2 True
5339     StartSketch "XY", Nothing, 0.0#
5340     p = LocalPoint(0.0#, 0.0#, 0.0#)
5341     q = p
5342     p(0) = p(0) - 0.01#
5343     p(1) = p(1) - 0.015#
5344     q(0) = q(0) + 0.01#
5345     q(1) = q(1) + 0.015#
5346     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5347     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5349     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5350     EndEntity
5351     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5352     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5353     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5355     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5357     doc.SketchManager.InsertSketch True
5358     Set feature = NewestFeature()
5359     Remember "0", feature
5360     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5361     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5363     doc.ClearSelection2 True
5364     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5366     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5368     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5369     Remember "1", feature
5370     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5371     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5373     doc.ClearSelection2 True
5374     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5375     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5376     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5377     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5379     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5380     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5381     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5382     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5383     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5393     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5396     doc.ClearSelection2 True
5397     StartSketch "XY", Nothing, 0.0#
5398     p = LocalPoint(0.0#, 0.0#, 0.0#)
5399     q = p
5400     p(0) = p(0) - 0.01#
5401     p(1) = p(1) - 0.015#
5402     q(0) = q(0) + 0.01#
5403     q(1) = q(1) + 0.015#
5404     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5405     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5407     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5408     EndEntity
5409     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5410     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5411     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5413     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5415     doc.SketchManager.InsertSketch True
5416     Set feature = NewestFeature()
5417     Remember "0", feature
5418     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5419     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5421     doc.ClearSelection2 True
5422     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5424     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5426     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5427     Remember "1", feature
5428     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5431     doc.ClearSelection2 True
5432     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5433     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5434     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5435     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5437     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5438     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5439     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5440     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5441     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5449     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5452     doc.ClearSelection2 True
5453     StartSketch "XY", Nothing, 0.0#
5454     p = LocalPoint(0.0#, 0.0#, 0.0#)
5455     q = p
5456     p(0) = p(0) - 0.01#
5457     p(1) = p(1) - 0.015#
5458     q(0) = q(0) + 0.01#
5459     q(1) = q(1) + 0.015#
5460     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5461     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5463     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5464     EndEntity
5465     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5466     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5467     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5469     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5471     doc.SketchManager.InsertSketch True
5472     Set feature = NewestFeature()
5473     Remember "0", feature
5474     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5477     doc.ClearSelection2 True
5478     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5480     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5482     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5483     Remember "1", feature
5484     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5487     doc.ClearSelection2 True
5488     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5490     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5491     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5492     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5500     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5503     doc.ClearSelection2 True
5504     StartSketch "XY", Nothing, 0.0#
5505     p = LocalPoint(0.0#, 0.0#, 0.0#)
5506     q = p
5507     p(0) = p(0) - 0.01#
5508     p(1) = p(1) - 0.015#
5509     q(0) = q(0) + 0.01#
5510     q(1) = q(1) + 0.015#
5511     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5512     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5514     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5515     EndEntity
5516     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5517     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5518     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5520     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5522     doc.SketchManager.InsertSketch True
5523     Set feature = NewestFeature()
5524     Remember "0", feature
5525     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5528     doc.ClearSelection2 True
5529     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5531     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5533     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5534     Remember "1", feature
5535     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5538     doc.ClearSelection2 True
5539     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5541     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5542     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5543     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5551     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5554     doc.ClearSelection2 True
5555     StartSketch "XY", Nothing, 0.0#
5556     p = LocalPoint(0.0#, 0.0#, 0.0#)
5557     q = p
5558     p(0) = p(0) - 0.01#
5559     p(1) = p(1) - 0.015#
5560     q(0) = q(0) + 0.01#
5561     q(1) = q(1) + 0.015#
5562     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5563     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5565     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5566     EndEntity
5567     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5568     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5569     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5571     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5573     doc.SketchManager.InsertSketch True
5574     Set feature = NewestFeature()
5575     Remember "0", feature
5576     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5579     doc.ClearSelection2 True
5580     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5582     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5584     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5585     Remember "1", feature
5586     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5587     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5589     doc.ClearSelection2 True
5590     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5591     If swMajor >= 34 Then
5592         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5594         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5597         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5599     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5600     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5608     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5609     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5611     doc.ClearSelection2 True
5612     StartSketch "XY", Nothing, 0.0#
5613     p = LocalPoint(0.0#, 0.0#, 0.0#)
5614     q = p
5615     p(0) = p(0) - 0.01#
5616     p(1) = p(1) - 0.015#
5617     q(0) = q(0) + 0.01#
5618     q(1) = q(1) + 0.015#
5619     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5620     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5622     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5623     EndEntity
5624     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5625     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5626     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5628     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5630     doc.SketchManager.InsertSketch True
5631     Set feature = NewestFeature()
5632     Remember "0", feature
5633     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5636     doc.ClearSelection2 True
5637     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5639     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5641     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5642     Remember "1", feature
5643     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5646     doc.ClearSelection2 True
5647     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5648     If swMajor >= 34 Then
5649         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5651         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5654         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5656     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5657     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5665     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5668     doc.ClearSelection2 True
5669     StartSketch "XY", Nothing, 0.0#
5670     p = LocalPoint(0.0#, 0.0#, 0.0#)
5671     q = p
5672     p(0) = p(0) - 0.01#
5673     p(1) = p(1) - 0.015#
5674     q(0) = q(0) + 0.01#
5675     q(1) = q(1) + 0.015#
5676     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5677     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5679     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5680     EndEntity
5681     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5682     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5683     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5685     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5687     doc.SketchManager.InsertSketch True
5688     Set feature = NewestFeature()
5689     Remember "0", feature
5690     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5693     doc.ClearSelection2 True
5694     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5696     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5698     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5699     Remember "1", feature
5700     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5703     doc.ClearSelection2 True
5704     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5705     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5706     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
5749     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5752     doc.ClearSelection2 True
5753     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5754     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5755     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5763     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5766     doc.ClearSelection2 True
5767     StartSketch "XY", Nothing, 0.0#
5768     p = LocalPoint(0.0#, 0.0#, 0.0#)
5769     q = p
5770     p(0) = p(0) - 0.01#
5771     p(1) = p(1) - 0.015#
5772     q(0) = q(0) + 0.01#
5773     q(1) = q(1) + 0.015#
5774     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5775     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5777     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5778     EndEntity
5779     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5780     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5781     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5783     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5785     doc.SketchManager.InsertSketch True
5786     Set feature = NewestFeature()
5787     Remember "0", feature
5788     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5791     doc.ClearSelection2 True
5792     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5794     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5796     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5797     Remember "1", feature
5798     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
5799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5801     doc.ClearSelection2 True
5802     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5804     doc.InsertFeatureShell 0.0015#, False
5805     Set feature = NewestFeature()
5806     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5808     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5809     Remember "2", feature
End Sub

Private Sub Build18()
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
5852     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
5853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5855     doc.ClearSelection2 True
5856     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5858     doc.InsertFeatureShell 0.002#, False
5859     Set feature = NewestFeature()
5860     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5862     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5863     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5874     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5875     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5877     doc.ClearSelection2 True
5878     StartSketch "XY", Nothing, 0.0#
5879     p = LocalPoint(0.0#, 0.0#, 0.0#)
5880     q = LocalPoint(0.06#, 0.04#, 0.0#)
5881     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5882     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5884     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5885     EndEntity
5886     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5887     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5888     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5890     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5892     doc.SketchManager.InsertSketch True
5893     Set feature = NewestFeature()
5894     Remember "0", feature
5895     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5896     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5898     doc.ClearSelection2 True
5899     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5901     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5903     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5904     Remember "1", feature
5905     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5908     doc.ClearSelection2 True
5909     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5910     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5912     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5913     Remember "hole", feature
5914     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5917     doc.ClearSelection2 True
5918     Set axis1 = WorldAxis(1, 0, 0)
5919     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5921     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5923     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5925     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5926     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5928     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5930     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5931     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5942     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5945     doc.ClearSelection2 True
5946     StartSketch "XY", Nothing, 0.0#
5947     p = LocalPoint(0.0#, 0.0#, 0.0#)
5948     q = LocalPoint(0.06#, 0.04#, 0.0#)
5949     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5950     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5952     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5953     EndEntity
5954     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5955     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5956     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5958     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5960     doc.SketchManager.InsertSketch True
5961     Set feature = NewestFeature()
5962     Remember "0", feature
5963     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5966     doc.ClearSelection2 True
5967     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5969     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5971     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5972     Remember "1", feature
5973     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5976     doc.ClearSelection2 True
5977     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5978     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5980     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5981     Remember "hole", feature
5982     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5985     doc.ClearSelection2 True
5986     Set axis1 = WorldAxis(1, 0, 0)
5987     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5991     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5993     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5994     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5996     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5998     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5999     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6008     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6011     doc.ClearSelection2 True
6012     StartSketch "XY", Nothing, 0.0#
6013     p = LocalPoint(0.0#, 0.0#, 0.0#)
6014     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6015     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6017     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6018     EndEntity
6019     Require segment, "Sketch entity creation failed"
6020     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6022     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6024     doc.SketchManager.InsertSketch True
6025     Set feature = NewestFeature()
6026     Remember "0", feature
6027     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6030     doc.ClearSelection2 True
6031     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6033     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6035     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6036     Remember "1", feature
6037     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6040     doc.ClearSelection2 True
6041     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6042     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6044     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6045     Remember "hole", feature
6046     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6049     doc.ClearSelection2 True
6050     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6052     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6054     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6055     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6057     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6059     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6060     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6069     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6072     doc.ClearSelection2 True
6073     StartSketch "XY", Nothing, 0.0#
6074     p = LocalPoint(0.0#, 0.0#, 0.0#)
6075     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6076     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6078     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6079     EndEntity
6080     Require segment, "Sketch entity creation failed"
6081     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6083     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6085     doc.SketchManager.InsertSketch True
6086     Set feature = NewestFeature()
6087     Remember "0", feature
6088     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6091     doc.ClearSelection2 True
6092     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6094     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6096     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6097     Remember "1", feature
6098     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6101     doc.ClearSelection2 True
6102     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6103     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6105     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6106     Remember "hole", feature
6107     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6110     doc.ClearSelection2 True
6111     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6113     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6115     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6116     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6118     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6120     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6121     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6129     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6132     doc.ClearSelection2 True
6133     StartSketch "XY", Nothing, 0.0#
6134     p = LocalPoint(0.0#, 0.0#, 0.0#)
6135     q = p
6136     p(0) = p(0) - 0.01#
6137     p(1) = p(1) - 0.015#
6138     q(0) = q(0) + 0.01#
6139     q(1) = q(1) + 0.015#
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
6154     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6157     doc.ClearSelection2 True
6158     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6160     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6162     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6163     Remember "1", feature
6164     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6167     doc.ClearSelection2 True
6168     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6169     p = LocalPoint(0.0#, 0.015#, 0.005#)
6170     q = p
6171     p(0) = p(0) - 0.0025#
6172     p(1) = p(1) - 0.0025#
6173     q(0) = q(0) + 0.0025#
6174     q(1) = q(1) + 0.0025#
6175     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6176     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6178     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6179     EndEntity
6180     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6181     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6182     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6184     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6186     doc.SketchManager.InsertSketch True
6187     Set feature = NewestFeature()
6188     Remember "boss_profile", feature
6189     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6192     doc.ClearSelection2 True
6193     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6195     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6197     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6198     Remember "boss", feature
6199     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6202     doc.ClearSelection2 True
6203     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6207     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6208     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6210     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6212     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6213     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
6256     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6259     doc.ClearSelection2 True
6260     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6261     p = LocalPoint(0.0#, 0.015#, 0.005#)
6262     q = p
6263     p(0) = p(0) - 0.003#
6264     p(1) = p(1) - 0.0025#
6265     q(0) = q(0) + 0.003#
6266     q(1) = q(1) + 0.0025#
6267     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6268     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6270     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6271     EndEntity
6272     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6273     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6274     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6276     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6278     doc.SketchManager.InsertSketch True
6279     Set feature = NewestFeature()
6280     Remember "boss_profile", feature
6281     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6284     doc.ClearSelection2 True
6285     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6287     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6289     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6290     Remember "boss", feature
6291     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6292     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6294     doc.ClearSelection2 True
6295     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6297     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6299     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6300     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6302     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6304     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6305     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6314     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6315     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6317     doc.ClearSelection2 True
6318     StartSketch "XY", Nothing, 0.0#
6319     p = LocalPoint(0.0#, 0.0#, 0.0#)
6320     q = LocalPoint(0.03#, 0.0#, 0.0#)
6321     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6322     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6324     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6325     EndEntity
6326     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6328     segment.ConstructionGeometry = False
6329     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6330     p = LocalPoint(0.03#, 0.0#, 0.0#)
6331     q = LocalPoint(0.04#, 0.01#, 0.0#)
6332     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6333     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6334     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6336     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6337     EndEntity
6338     Require segment, "Sketch entity creation failed"
6339     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6340     p = LocalPoint(0.04#, 0.01#, 0.0#)
6341     q = LocalPoint(0.04#, 0.03#, 0.0#)
6342     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6343     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6345     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6346     EndEntity
6347     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6349     segment.ConstructionGeometry = False
6350     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6352     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6354     doc.SketchManager.InsertSketch True
6355     Set feature = NewestFeature()
6356     Remember "path", feature
6357     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6360     doc.ClearSelection2 True
6361     StartSketch "YZ", Nothing, 0.0#
6362     p = LocalPoint(0.0#, 0.0#, 0.0#)
6363     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6364     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6366     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6367     EndEntity
6368     Require segment, "Sketch entity creation failed"
6369     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6371     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6373     doc.SketchManager.InsertSketch True
6374     Set feature = NewestFeature()
6375     Remember "profile", feature
6376     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6379     doc.ClearSelection2 True
6380     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6382     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6383     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6385     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6387     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6388     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6397     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6400     doc.ClearSelection2 True
6401     StartSketch "XY", Nothing, 0.0#
6402     p = LocalPoint(0.0#, 0.0#, 0.0#)
6403     q = LocalPoint(0.03#, 0.0#, 0.0#)
6404     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6405     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6407     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6408     EndEntity
6409     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6411     segment.ConstructionGeometry = False
6412     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6413     p = LocalPoint(0.03#, 0.0#, 0.0#)
6414     q = LocalPoint(0.04#, 0.01#, 0.0#)
6415     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6416     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6417     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6419     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6420     EndEntity
6421     Require segment, "Sketch entity creation failed"
6422     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6423     p = LocalPoint(0.04#, 0.01#, 0.0#)
6424     q = LocalPoint(0.04#, 0.03#, 0.0#)
6425     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6426     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6428     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6429     EndEntity
6430     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6432     segment.ConstructionGeometry = False
6433     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6435     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6437     doc.SketchManager.InsertSketch True
6438     Set feature = NewestFeature()
6439     Remember "path", feature
6440     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6443     doc.ClearSelection2 True
6444     StartSketch "YZ", Nothing, 0.0#
6445     p = LocalPoint(0.0#, 0.0#, 0.0#)
6446     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6447     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6449     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6450     EndEntity
6451     Require segment, "Sketch entity creation failed"
6452     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6454     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6456     doc.SketchManager.InsertSketch True
6457     Set feature = NewestFeature()
6458     Remember "profile", feature
6459     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6462     doc.ClearSelection2 True
6463     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6465     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6466     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6468     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6470     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6471     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6480     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6483     doc.ClearSelection2 True
6484     StartSketch "XY", Nothing, 0.0#
6485     p = LocalPoint(0.0#, 0.0#, 0.0#)
6486     q = p
6487     p(0) = p(0) - 0.01#
6488     p(1) = p(1) - 0.01#
6489     q(0) = q(0) + 0.01#
6490     q(1) = q(1) + 0.01#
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
6504     Remember "bottom", feature
6505     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6508     doc.ClearSelection2 True
6509     StartSketch "XY", Nothing, 0.03#
6510     p = LocalPoint(0.0#, 0.0#, 0.03#)
6511     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6512     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6514     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6515     EndEntity
6516     Require segment, "Sketch entity creation failed"
6517     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6519     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6521     doc.SketchManager.InsertSketch True
6522     Set feature = NewestFeature()
6523     Remember "top", feature
6524     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6525     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6527     doc.ClearSelection2 True
6528     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6530     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6531     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6533     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6535     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6536     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6545     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6548     doc.ClearSelection2 True
6549     StartSketch "XY", Nothing, 0.0#
6550     p = LocalPoint(0.0#, 0.0#, 0.0#)
6551     q = p
6552     p(0) = p(0) - 0.01#
6553     p(1) = p(1) - 0.01#
6554     q(0) = q(0) + 0.01#
6555     q(1) = q(1) + 0.01#
6556     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6557     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6559     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6560     EndEntity
6561     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6562     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6563     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6565     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6567     doc.SketchManager.InsertSketch True
6568     Set feature = NewestFeature()
6569     Remember "bottom", feature
6570     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6573     doc.ClearSelection2 True
6574     StartSketch "XY", Nothing, 0.04#
6575     p = LocalPoint(0.0#, 0.0#, 0.04#)
6576     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6577     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6579     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6580     EndEntity
6581     Require segment, "Sketch entity creation failed"
6582     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6584     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6586     doc.SketchManager.InsertSketch True
6587     Set feature = NewestFeature()
6588     Remember "top", feature
6589     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6592     doc.ClearSelection2 True
6593     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6595     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6596     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6598     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6600     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6601     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6610     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6613     doc.ClearSelection2 True
6614     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6616     Set feature = doc.FirstFeature()
6617     Remember "0", feature
6618     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6621     doc.ClearSelection2 True
6622     StartSketch "XY", Nothing, 0.0#
6623     p = LocalPoint(0.0#, 0.0#, 0.0#)
6624     q = p
6625     p(0) = p(0) - 0.01#
6626     p(1) = p(1) - 0.015#
6627     q(0) = q(0) + 0.01#
6628     q(1) = q(1) + 0.015#
6629     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6630     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6632     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6633     EndEntity
6634     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6635     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6636     Set widthDimension = lastDimension
6637     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6639     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6641     doc.SketchManager.InsertSketch True
6642     Set feature = NewestFeature()
6643     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6644     Set widthDimension = Nothing
6645     Remember "1", feature
6646     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6649     doc.ClearSelection2 True
6650     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6652     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6654     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6655     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6657     Set display = feature.GetFirstDisplayDimension()
6658     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6660     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6661     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6670     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6673     doc.ClearSelection2 True
6674     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6676     Set feature = doc.FirstFeature()
6677     Remember "0", feature
6678     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6679     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6681     doc.ClearSelection2 True
6682     StartSketch "XY", Nothing, 0.0#
6683     p = LocalPoint(0.0#, 0.0#, 0.0#)
6684     q = p
6685     p(0) = p(0) - 0.0125#
6686     p(1) = p(1) - 0.015#
6687     q(0) = q(0) + 0.0125#
6688     q(1) = q(1) + 0.015#
6689     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6690     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6692     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6693     EndEntity
6694     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6695     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6696     Set widthDimension = lastDimension
6697     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6699     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6701     doc.SketchManager.InsertSketch True
6702     Set feature = NewestFeature()
6703     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6704     Set widthDimension = Nothing
6705     Remember "1", feature
6706     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6709     doc.ClearSelection2 True
6710     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6712     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6714     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6715     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6717     Set display = feature.GetFirstDisplayDimension()
6718     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6720     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6721     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6728     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6731     doc.ClearSelection2 True
6732     StartSketch "XY", Nothing, 0.015#
6733     p = LocalPoint(0.0#, 0.0#, 0.015#)
6734     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6735     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6737     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6738     EndEntity
6739     Require segment, "Sketch entity creation failed"
6740     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6742     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6744     doc.SketchManager.InsertSketch True
6745     Set feature = NewestFeature()
6746     Remember "0", feature
6747     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6750     doc.ClearSelection2 True
6751     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6753     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6755     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6756     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6763     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6766     doc.ClearSelection2 True
6767     StartSketch "XY", Nothing, 0.02#
6768     p = LocalPoint(0.0#, 0.0#, 0.02#)
6769     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6770     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6772     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6773     EndEntity
6774     Require segment, "Sketch entity creation failed"
6775     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6777     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6779     doc.SketchManager.InsertSketch True
6780     Set feature = NewestFeature()
6781     Remember "0", feature
6782     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6785     doc.ClearSelection2 True
6786     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6788     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6790     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6791     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6799     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6802     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6804     doc.SketchManager.Insert3DSketch True
6805     p = Array(0.0#, 0.0#, 0.0#)
6806     q = Array(0.02#, 0.0#, 0.0#)
6807     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6808     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6810     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6811     EndEntity
6812     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6814     segment.ConstructionGeometry = False
6815     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6816     p = Array(0.02#, 0.0#, 0.0#)
6817     q = Array(0.02#, 0.02#, 0.01#)
6818     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6819     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6821     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6822     EndEntity
6823     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6825     segment.ConstructionGeometry = False
6826     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6828     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6830     doc.SketchManager.Insert3DSketch True
6831     Set feature = NewestFeature()
6832     Remember "path", feature
6833     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6836     doc.ClearSelection2 True
6837     StartSketch "YZ", Nothing, 0.0#
6838     p = LocalPoint(0.0#, 0.0#, 0.0#)
6839     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6840     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6842     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6843     EndEntity
6844     Require segment, "Sketch entity creation failed"
6845     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6849     doc.SketchManager.InsertSketch True
6850     Set feature = NewestFeature()
6851     Remember "profile", feature
6852     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6855     doc.ClearSelection2 True
6856     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6858     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6859     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6861     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6863     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6864     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6872     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6875     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6877     doc.SketchManager.Insert3DSketch True
6878     p = Array(0.0#, 0.0#, 0.0#)
6879     q = Array(0.02#, 0.0#, 0.0#)
6880     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6881     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6883     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6884     EndEntity
6885     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6887     segment.ConstructionGeometry = False
6888     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6889     p = Array(0.02#, 0.0#, 0.0#)
6890     q = Array(0.02#, 0.02#, 0.015#)
6891     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6892     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6894     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6895     EndEntity
6896     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6898     segment.ConstructionGeometry = False
6899     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6901     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6903     doc.SketchManager.Insert3DSketch True
6904     Set feature = NewestFeature()
6905     Remember "path", feature
6906     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6907     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6909     doc.ClearSelection2 True
6910     StartSketch "YZ", Nothing, 0.0#
6911     p = LocalPoint(0.0#, 0.0#, 0.0#)
6912     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6913     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6915     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6916     EndEntity
6917     Require segment, "Sketch entity creation failed"
6918     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6920     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6922     doc.SketchManager.InsertSketch True
6923     Set feature = NewestFeature()
6924     Remember "profile", feature
6925     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6928     doc.ClearSelection2 True
6929     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6931     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6932     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6934     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6936     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6937     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6946     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6949     doc.ClearSelection2 True
6950     StartSketch "XY", Nothing, 0.0#
6951     p = LocalPoint(0.0#, 0.0#, 0.0#)
6952     q = p
6953     p(0) = p(0) - 0.01#
6954     p(1) = p(1) - 0.015#
6955     q(0) = q(0) + 0.01#
6956     q(1) = q(1) + 0.015#
6957     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6958     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6960     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6961     EndEntity
6962     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6963     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6964     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6966     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6968     doc.SketchManager.InsertSketch True
6969     Set feature = NewestFeature()
6970     Remember "0", feature
6971     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6972     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6974     doc.ClearSelection2 True
6975     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6977     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6979     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6980     Remember "1", feature
6981     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6984     doc.ClearSelection2 True
6985     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6987     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6989     doc.GraphicsRedraw2
6990     Set feature = lastFeature
6991     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7000     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7003     doc.ClearSelection2 True
7004     StartSketch "XY", Nothing, 0.0#
7005     p = LocalPoint(0.0#, 0.0#, 0.0#)
7006     q = p
7007     p(0) = p(0) - 0.01#
7008     p(1) = p(1) - 0.015#
7009     q(0) = q(0) + 0.01#
7010     q(1) = q(1) + 0.015#
7011     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7012     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7014     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7015     EndEntity
7016     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7017     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7018     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7020     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7022     doc.SketchManager.InsertSketch True
7023     Set feature = NewestFeature()
7024     Remember "0", feature
7025     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7028     doc.ClearSelection2 True
7029     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7031     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7033     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7034     Remember "1", feature
7035     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7038     doc.ClearSelection2 True
7039     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7041     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7043     doc.GraphicsRedraw2
7044     Set feature = lastFeature
7045     Remember "2", feature
7046     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7049     doc.ClearSelection2 True
7050     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7052     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7054     doc.GraphicsRedraw2
7055     Set feature = lastFeature
7056     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7063     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7066     doc.ClearSelection2 True
7067     StartSketch "XY", Nothing, 0.0#
7068     p = LocalPoint(0.0#, 0.0#, 0.0#)
7069     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7070     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7072     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7073     EndEntity
7074     Require segment, "Sketch entity creation failed"
7075     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7077     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7079     doc.SketchManager.InsertSketch True
7080     Set feature = NewestFeature()
7081     Remember "0", feature
7082     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7083     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7085     doc.ClearSelection2 True
7086     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7088     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7090     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7091     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7099     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7102     doc.ClearSelection2 True
7103     StartSketch "XY", Nothing, 0.0#
7104     p = LocalPoint(0.0#, 0.0#, 0.0#)
7105     q = LocalPoint(0.1#, 0.06#, 0.0#)
7106     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7107     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7109     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7110     EndEntity
7111     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7112     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7113     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7115     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7117     doc.SketchManager.InsertSketch True
7118     Set feature = NewestFeature()
7119     Remember "0", feature
7120     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7123     doc.ClearSelection2 True
7124     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7125     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7133     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7134     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7136     doc.ClearSelection2 True
7137     StartSketch "XY", Nothing, 0.0#
7138     p = LocalPoint(0.0#, 0.0#, 0.0#)
7139     q = LocalPoint(0.1#, 0.06#, 0.0#)
7140     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7141     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7143     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7144     EndEntity
7145     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7146     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7147     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7149     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7151     doc.SketchManager.InsertSketch True
7152     Set feature = NewestFeature()
7153     Remember "0", feature
7154     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7157     doc.ClearSelection2 True
7158     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7159     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7168     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7171     doc.ClearSelection2 True
7172     StartSketch "XY", Nothing, 0.0#
7173     p = LocalPoint(0.0#, 0.0#, 0.0#)
7174     q = LocalPoint(0.1#, 0.06#, 0.0#)
7175     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7176     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7178     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7179     EndEntity
7180     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7181     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7182     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7184     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7186     doc.SketchManager.InsertSketch True
7187     Set feature = NewestFeature()
7188     Remember "0", feature
7189     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7192     doc.ClearSelection2 True
7193     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7194     Remember "1", feature
7195     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7198     doc.ClearSelection2 True
7199     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7200     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7201     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7210     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7213     doc.ClearSelection2 True
7214     StartSketch "XY", Nothing, 0.0#
7215     p = LocalPoint(0.0#, 0.0#, 0.0#)
7216     q = LocalPoint(0.1#, 0.06#, 0.0#)
7217     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7218     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7220     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7221     EndEntity
7222     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7223     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7224     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7226     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7228     doc.SketchManager.InsertSketch True
7229     Set feature = NewestFeature()
7230     Remember "0", feature
7231     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7232     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7234     doc.ClearSelection2 True
7235     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7236     Remember "1", feature
7237     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7240     doc.ClearSelection2 True
7241     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7242     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7243     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7252     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7255     doc.ClearSelection2 True
7256     StartSketch "XY", Nothing, 0.0#
7257     p = LocalPoint(0.0#, 0.0#, 0.0#)
7258     q = LocalPoint(0.1#, 0.06#, 0.0#)
7259     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7260     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7262     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7263     EndEntity
7264     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7265     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7266     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7268     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7270     doc.SketchManager.InsertSketch True
7271     Set feature = NewestFeature()
7272     Remember "0", feature
7273     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7274     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7276     doc.ClearSelection2 True
7277     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7278     Remember "1", feature
7279     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7280     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7282     doc.ClearSelection2 True
7283     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7284     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7285     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7294     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7297     doc.ClearSelection2 True
7298     StartSketch "XY", Nothing, 0.0#
7299     p = LocalPoint(0.0#, 0.0#, 0.0#)
7300     q = LocalPoint(0.1#, 0.06#, 0.0#)
7301     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7302     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7304     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7305     EndEntity
7306     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7307     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7308     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7310     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7312     doc.SketchManager.InsertSketch True
7313     Set feature = NewestFeature()
7314     Remember "0", feature
7315     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7318     doc.ClearSelection2 True
7319     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7320     Remember "1", feature
7321     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7324     doc.ClearSelection2 True
7325     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7326     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7327     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7336     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7339     doc.ClearSelection2 True
7340     StartSketch "XY", Nothing, 0.0#
7341     p = LocalPoint(0.0#, 0.0#, 0.0#)
7342     q = LocalPoint(0.1#, 0.06#, 0.0#)
7343     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7344     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7346     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7347     EndEntity
7348     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7349     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7350     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7352     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7354     doc.SketchManager.InsertSketch True
7355     Set feature = NewestFeature()
7356     Remember "0", feature
7357     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7360     doc.ClearSelection2 True
7361     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7362     Remember "1", feature
7363     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7366     doc.ClearSelection2 True
7367     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7368     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7369     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7379     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7382     doc.ClearSelection2 True
7383     StartSketch "XY", Nothing, 0.0#
7384     p = LocalPoint(0.0#, 0.0#, 0.0#)
7385     q = LocalPoint(0.1#, 0.06#, 0.0#)
7386     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7387     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7389     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7390     EndEntity
7391     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7392     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7393     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7395     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7397     doc.SketchManager.InsertSketch True
7398     Set feature = NewestFeature()
7399     Remember "0", feature
7400     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7403     doc.ClearSelection2 True
7404     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7405     Remember "1", feature
7406     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7409     doc.ClearSelection2 True
7410     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7411     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7412     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7413     Remember "2", feature
End Sub

Private Sub Build46()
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
7450     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7453     doc.ClearSelection2 True
7454     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7455     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7456     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7457     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7466     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7469     doc.ClearSelection2 True
7470     StartSketch "XY", Nothing, 0.0#
7471     p = LocalPoint(0.0#, 0.0#, 0.0#)
7472     q = LocalPoint(0.1#, 0.06#, 0.0#)
7473     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7474     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7476     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7477     EndEntity
7478     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7479     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7480     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7482     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7484     doc.SketchManager.InsertSketch True
7485     Set feature = NewestFeature()
7486     Remember "0", feature
7487     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7490     doc.ClearSelection2 True
7491     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7492     Remember "1", feature
7493     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7496     doc.ClearSelection2 True
7497     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7498     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7499     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7512     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7515     doc.ClearSelection2 True
7516     StartSketch "XY", Nothing, 0.0#
7517     p = LocalPoint(0.0#, 0.0#, 0.0#)
7518     q = LocalPoint(0.1#, 0.06#, 0.0#)
7519     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7520     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7522     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7523     EndEntity
7524     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7525     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7526     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7528     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7530     doc.SketchManager.InsertSketch True
7531     Set feature = NewestFeature()
7532     Remember "0", feature
7533     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7536     doc.ClearSelection2 True
7537     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7538     Remember "1", feature
7539     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7542     doc.ClearSelection2 True
7543     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7544     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7545     Set flangeEdges(0) = segment
7546     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7547     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7548     Set flangeEdges(1) = segment
7549     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7550     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7551     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7552     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7561     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7564     doc.ClearSelection2 True
7565     StartSketch "XY", Nothing, 0.0#
7566     p = LocalPoint(0.0#, 0.0#, 0.0#)
7567     q = LocalPoint(0.1#, 0.06#, 0.0#)
7568     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7569     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7571     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7572     EndEntity
7573     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7574     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7575     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7577     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7579     doc.SketchManager.InsertSketch True
7580     Set feature = NewestFeature()
7581     Remember "0", feature
7582     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7585     doc.ClearSelection2 True
7586     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7587     Remember "1", feature
7588     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7591     doc.ClearSelection2 True
7592     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7593     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7594     Set flangeEdges(0) = segment
7595     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7596     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7597     Set flangeEdges(1) = segment
7598     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7599     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7600     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7601     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7610     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7613     doc.ClearSelection2 True
7614     StartSketch "XY", Nothing, 0.0#
7615     p = LocalPoint(0.0#, 0.0#, 0.0#)
7616     q = LocalPoint(0.1#, 0.06#, 0.0#)
7617     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7618     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7620     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7621     EndEntity
7622     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7623     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7624     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7626     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7628     doc.SketchManager.InsertSketch True
7629     Set feature = NewestFeature()
7630     Remember "0", feature
7631     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7634     doc.ClearSelection2 True
7635     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7636     Remember "1", feature
7637     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7640     doc.ClearSelection2 True
7641     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7642     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7643     Set flangeEdges(0) = segment
7644     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7645     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7646     Set flangeEdges(1) = segment
7647     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7648     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7649     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7650     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7659     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7662     doc.ClearSelection2 True
7663     StartSketch "XY", Nothing, 0.0#
7664     p = LocalPoint(0.0#, 0.0#, 0.0#)
7665     q = LocalPoint(0.1#, 0.06#, 0.0#)
7666     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7667     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7669     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7670     EndEntity
7671     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7672     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7673     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7675     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7677     doc.SketchManager.InsertSketch True
7678     Set feature = NewestFeature()
7679     Remember "0", feature
7680     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7683     doc.ClearSelection2 True
7684     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7685     Remember "1", feature
7686     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7689     doc.ClearSelection2 True
7690     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7691     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7692     Set flangeEdges(0) = segment
7693     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7694     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7695     Set flangeEdges(1) = segment
7696     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7697     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7698     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7699     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7708     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7711     doc.ClearSelection2 True
7712     StartSketch "XY", Nothing, 0.0#
7713     p = LocalPoint(0.0#, 0.0#, 0.0#)
7714     q = LocalPoint(0.1#, 0.06#, 0.0#)
7715     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7716     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7718     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7719     EndEntity
7720     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7721     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7722     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7724     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7726     doc.SketchManager.InsertSketch True
7727     Set feature = NewestFeature()
7728     Remember "0", feature
7729     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7732     doc.ClearSelection2 True
7733     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7734     Remember "1", feature
7735     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7738     doc.ClearSelection2 True
7739     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7740     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7741     Set flangeEdges(0) = segment
7742     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7743     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7744     Set flangeEdges(1) = segment
7745     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7746     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7747     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7748     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7757     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7760     doc.ClearSelection2 True
7761     StartSketch "XY", Nothing, 0.0#
7762     p = LocalPoint(0.0#, 0.0#, 0.0#)
7763     q = LocalPoint(0.1#, 0.06#, 0.0#)
7764     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7765     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7767     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7768     EndEntity
7769     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7770     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7771     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7773     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7775     doc.SketchManager.InsertSketch True
7776     Set feature = NewestFeature()
7777     Remember "0", feature
7778     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7781     doc.ClearSelection2 True
7782     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7783     Remember "1", feature
7784     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7787     doc.ClearSelection2 True
7788     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7789     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7790     Set flangeEdges(0) = segment
7791     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7792     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7793     Set flangeEdges(1) = segment
7794     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7795     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
7796     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7797     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7806     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7809     doc.ClearSelection2 True
7810     StartSketch "XY", Nothing, 0.0#
7811     p = LocalPoint(0.0#, 0.0#, 0.0#)
7812     q = LocalPoint(0.1#, 0.06#, 0.0#)
7813     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7814     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7816     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7817     EndEntity
7818     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7819     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7820     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7822     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7824     doc.SketchManager.InsertSketch True
7825     Set feature = NewestFeature()
7826     Remember "0", feature
7827     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7830     doc.ClearSelection2 True
7831     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7832     Remember "1", feature
7833     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7836     doc.ClearSelection2 True
7837     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7838     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7839     Remember "2", feature
7840     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7843     doc.ClearSelection2 True
7844     p = Array(0.05#, 0.06#, 0.022#)
7845     p(2) = FlangeTop(p(2), 2, 1)
7846     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
7847     Remember "3", feature
End Sub

Private Sub Build56()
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
7883     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7886     doc.ClearSelection2 True
7887     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7888     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7889     Remember "2", feature
7890     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7893     doc.ClearSelection2 True
7894     p = Array(0.05#, 0.06#, 0.022#)
7895     p(2) = FlangeTop(p(2), 2, 1)
7896     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
7897     Remember "3", feature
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
7918     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7921     doc.ClearSelection2 True
7922     StartSketch "XY", Nothing, 0.0#
7923     p = LocalPoint(0.0#, 0.0#, 0.0#)
7924     q = LocalPoint(0.1#, 0.06#, 0.0#)
7925     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7926     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7928     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7929     EndEntity
7930     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7931     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7932     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7934     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7936     doc.SketchManager.InsertSketch True
7937     Set feature = NewestFeature()
7938     Remember "0", feature
7939     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7940     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7942     doc.ClearSelection2 True
7943     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7944     Remember "1", feature
7945     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7948     doc.ClearSelection2 True
7949     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7950     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7951     Remember "2", feature
7952     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7955     doc.ClearSelection2 True
7956     p = Array(0.05#, 0.06#, 0.022#)
7957     p(2) = FlangeTop(p(2), 2, 1)
7958     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
7959     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7968     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7971     doc.ClearSelection2 True
7972     StartSketch "XY", Nothing, 0.0#
7973     p = LocalPoint(0.0#, 0.0#, 0.0#)
7974     q = LocalPoint(0.1#, 0.06#, 0.0#)
7975     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7976     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7978     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7979     EndEntity
7980     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7981     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7982     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7984     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7986     doc.SketchManager.InsertSketch True
7987     Set feature = NewestFeature()
7988     Remember "0", feature
7989     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7992     doc.ClearSelection2 True
7993     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7994     Remember "1", feature
7995     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7998     doc.ClearSelection2 True
7999     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8000     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8001     Remember "2", feature
8002     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8003     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8005     doc.ClearSelection2 True
8006     p = Array(0.05#, 0.06#, 0.022#)
8007     p(2) = FlangeTop(p(2), 2, 1)
8008     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8009     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8018     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8019     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8021     doc.ClearSelection2 True
8022     StartSketch "XY", Nothing, 0.0#
8023     p = LocalPoint(0.0#, 0.0#, 0.0#)
8024     q = LocalPoint(0.1#, 0.06#, 0.0#)
8025     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8026     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8028     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8029     EndEntity
8030     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8031     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8032     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8034     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8036     doc.SketchManager.InsertSketch True
8037     Set feature = NewestFeature()
8038     Remember "0", feature
8039     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8042     doc.ClearSelection2 True
8043     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8044     Remember "1", feature
8045     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8048     doc.ClearSelection2 True
8049     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8050     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8051     Set flangeEdges(0) = segment
8052     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
8053     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8054     Set flangeEdges(1) = segment
8055     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
8056     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8057     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8058     Remember "2", feature
8059     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8062     doc.ClearSelection2 True
8063     Set feature = FoldedFlatPattern()
8064     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8073     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8076     doc.ClearSelection2 True
8077     StartSketch "XY", Nothing, 0.0#
8078     p = LocalPoint(0.0#, 0.0#, 0.0#)
8079     q = LocalPoint(0.1#, 0.06#, 0.0#)
8080     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8081     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8083     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8084     EndEntity
8085     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8086     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8087     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8089     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8091     doc.SketchManager.InsertSketch True
8092     Set feature = NewestFeature()
8093     Remember "0", feature
8094     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8097     doc.ClearSelection2 True
8098     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8099     Remember "1", feature
8100     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8103     doc.ClearSelection2 True
8104     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8105     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8106     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8115     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8118     doc.ClearSelection2 True
8119     StartSketch "XY", Nothing, 0.0#
8120     p = LocalPoint(0.0#, 0.0#, 0.0#)
8121     q = LocalPoint(0.1#, 0.06#, 0.0#)
8122     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8123     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8125     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8126     EndEntity
8127     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8128     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8129     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8131     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8133     doc.SketchManager.InsertSketch True
8134     Set feature = NewestFeature()
8135     Remember "0", feature
8136     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8139     doc.ClearSelection2 True
8140     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8141     Remember "1", feature
8142     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8145     doc.ClearSelection2 True
8146     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8147     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8148     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8157     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8160     doc.ClearSelection2 True
8161     StartSketch "XY", Nothing, 0.0#
8162     p = LocalPoint(0.0#, 0.0#, 0.0#)
8163     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
8178     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8179     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8181     doc.ClearSelection2 True
8182     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8183     Remember "1", feature
8184     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8187     doc.ClearSelection2 True
8188     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8189     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8190     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8199     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8202     doc.ClearSelection2 True
8203     StartSketch "XY", Nothing, 0.0#
8204     p = LocalPoint(0.0#, 0.0#, 0.0#)
8205     q = LocalPoint(0.1#, 0.06#, 0.0#)
8206     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8207     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8209     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8210     EndEntity
8211     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8212     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8213     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8215     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8217     doc.SketchManager.InsertSketch True
8218     Set feature = NewestFeature()
8219     Remember "0", feature
8220     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8223     doc.ClearSelection2 True
8224     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8225     Remember "1", feature
8226     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8229     doc.ClearSelection2 True
8230     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8231     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8232     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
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
8267     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8270     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8272     doc.ClearSelection2 True
8273     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8274     Set feature = BreakCornerFeature(0.003#)
8275     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8283     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8286     doc.ClearSelection2 True
8287     StartSketch "XY", Nothing, 0.0#
8288     p = LocalPoint(0.0#, 0.0#, 0.0#)
8289     q = LocalPoint(0.1#, 0.06#, 0.0#)
8290     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8291     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8293     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8294     EndEntity
8295     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8296     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8297     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8299     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8301     doc.SketchManager.InsertSketch True
8302     Set feature = NewestFeature()
8303     Remember "0", feature
8304     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8307     doc.ClearSelection2 True
8308     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8309     Remember "1", feature
8310     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8313     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8315     doc.ClearSelection2 True
8316     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8317     Set feature = BreakCornerFeature(0.005#)
8318     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8326     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8329     doc.ClearSelection2 True
8330     StartSketch "XY", Nothing, 0.0#
8331     p = LocalPoint(0.0#, 0.0#, 0.0#)
8332     q = LocalPoint(0.1#, 0.06#, 0.0#)
8333     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8334     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8336     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8337     EndEntity
8338     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8339     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8340     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8342     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8344     doc.SketchManager.InsertSketch True
8345     Set feature = NewestFeature()
8346     Remember "0", feature
8347     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8350     doc.ClearSelection2 True
8351     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8352     Remember "1", feature
8353     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8356     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8358     doc.ClearSelection2 True
8359     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8360     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8361     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8362     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8363     Set feature = BreakCornerFeature(0.003#)
8364     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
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
8400     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8403     doc.ClearSelection2 True
8404     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8405     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8407     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8408     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8419     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8422     doc.ClearSelection2 True
8423     StartSketch "XY", Nothing, 0.0#
8424     p = LocalPoint(0.0#, 0.0#, 0.0#)
8425     q = LocalPoint(0.1#, 0.06#, 0.0#)
8426     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8427     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8429     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8430     EndEntity
8431     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8432     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8433     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8435     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8437     doc.SketchManager.InsertSketch True
8438     Set feature = NewestFeature()
8439     Remember "0", feature
8440     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8443     doc.ClearSelection2 True
8444     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8445     Remember "1", feature
8446     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8449     doc.ClearSelection2 True
8450     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8451     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8453     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8454     Remember "hole", feature
8455     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8456     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8458     doc.ClearSelection2 True
8459     Set axis1 = WorldAxis(1, 0, 0)
8460     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8462     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8464     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8466     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8467     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8469     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8471     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8472     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8483     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8484     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8486     doc.ClearSelection2 True
8487     StartSketch "XY", Nothing, 0.0#
8488     p = LocalPoint(0.0#, 0.0#, 0.0#)
8489     q = LocalPoint(0.1#, 0.06#, 0.0#)
8490     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8491     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8493     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8494     EndEntity
8495     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8496     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8497     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8499     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8501     doc.SketchManager.InsertSketch True
8502     Set feature = NewestFeature()
8503     Remember "0", feature
8504     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8505     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8507     doc.ClearSelection2 True
8508     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8509     Remember "1", feature
8510     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8513     doc.ClearSelection2 True
8514     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8515     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8517     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8518     Remember "hole", feature
8519     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8522     doc.ClearSelection2 True
8523     Set axis1 = WorldAxis(1, 0, 0)
8524     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8526     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8528     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8530     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8531     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8533     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8535     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8536     Remember "pattern", feature
8537     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8538     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8540     doc.ClearSelection2 True
8541     Set feature = ReferencePlane("YZ", 0.05#)
8542     Remember "4", feature
8543     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8546     doc.ClearSelection2 True
8547     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8549     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8551     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8552     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8554     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8555     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8557     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8559     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8560     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8571     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8574     doc.ClearSelection2 True
8575     StartSketch "XY", Nothing, 0.0#
8576     p = LocalPoint(0.0#, 0.0#, 0.0#)
8577     q = LocalPoint(0.1#, 0.06#, 0.0#)
8578     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8579     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8581     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8582     EndEntity
8583     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8584     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8585     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8587     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8589     doc.SketchManager.InsertSketch True
8590     Set feature = NewestFeature()
8591     Remember "0", feature
8592     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8595     doc.ClearSelection2 True
8596     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8597     Remember "1", feature
8598     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8601     doc.ClearSelection2 True
8602     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8603     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8605     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8606     Remember "hole", feature
8607     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8610     doc.ClearSelection2 True
8611     Set axis1 = WorldAxis(1, 0, 0)
8612     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8614     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8616     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8618     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8619     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8621     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8623     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8624     Remember "pattern", feature
8625     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8626     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8628     doc.ClearSelection2 True
8629     Set feature = ReferencePlane("YZ", 0.05#)
8630     Remember "4", feature
8631     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8634     doc.ClearSelection2 True
8635     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8637     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8639     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8640     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8642     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8643     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8645     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8647     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8648     Remember "5", feature
8649     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8650     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8652     doc.ClearSelection2 True
8653     Set feature = FoldedFlatPattern()
8654     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8660     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8663     doc.ClearSelection2 True
8664     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8665     Set feature = InsertComponent("P01a", "block", transform, True)
8666     Remember "0", feature
8667     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8668     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8670     doc.ClearSelection2 True
8671     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8672     Set feature = InsertComponent("P02a", "ring", transform, False)
8673     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
8679     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8682     doc.ClearSelection2 True
8683     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8684     Set feature = InsertComponent("P01a", "block", transform, True)
8685     Remember "0", feature
8686     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8689     doc.ClearSelection2 True
8690     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8691     Set feature = InsertComponent("P02a", "ring", transform, False)
8692     Remember "1", feature
8693     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8696     doc.ClearSelection2 True
8697     Set feature = components("block")
8698     Ground feature, False
8699     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8705     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8708     doc.ClearSelection2 True
8709     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8710     Set feature = InsertComponent("P01a", "block", transform, True)
8711     Remember "0", feature
8712     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8713     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8715     doc.ClearSelection2 True
8716     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8717     Set feature = InsertComponent("P02a", "ring", transform, False)
8718     Remember "1", feature
8719     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8722     doc.ClearSelection2 True
8723     Set feature = components("ring")
8724     Ground feature, True
8725     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8731     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8734     doc.ClearSelection2 True
8735     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8736     Set feature = InsertComponent("P01a", "block", transform, True)
8737     Remember "0", feature
8738     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8741     doc.ClearSelection2 True
8742     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8743     Set feature = InsertComponent("P02a", "ring", transform, False)
8744     Remember "1", feature
8745     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8748     doc.ClearSelection2 True
8749     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8751     feature.Visible = 0
8752     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8758     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8761     doc.ClearSelection2 True
8762     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8763     Set feature = InsertComponent("P01a", "block", transform, True)
8764     Remember "0", feature
8765     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8768     doc.ClearSelection2 True
8769     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8770     Set feature = InsertComponent("P02a", "ring", transform, False)
8771     Remember "1", feature
8772     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8775     doc.ClearSelection2 True
8776     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
8778     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
8779     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
8785     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8788     doc.ClearSelection2 True
8789     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8790     Set feature = InsertComponent("P01a", "block", transform, True)
8791     Remember "0", feature
8792     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8795     doc.ClearSelection2 True
8796     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8797     Set feature = InsertComponent("P02a", "ring", transform, False)
8798     Remember "1", feature
8799     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8802     doc.ClearSelection2 True
8803     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8805     doc.ClearSelection2 True
8806     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8807     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8808     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8809     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
8815     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8818     doc.ClearSelection2 True
8819     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8820     Set feature = InsertComponent("P01a", "block", transform, True)
8821     Remember "0", feature
8822     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8825     doc.ClearSelection2 True
8826     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8827     Set feature = InsertComponent("P02a", "ring", transform, False)
8828     Remember "1", feature
8829     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8830     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8832     doc.ClearSelection2 True
8833     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8835     doc.ClearSelection2 True
8836     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8837     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8838     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8839     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
8845     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8848     doc.ClearSelection2 True
8849     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8850     Set feature = InsertComponent("P01a", "block", transform, True)
8851     Remember "0", feature
8852     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8855     doc.ClearSelection2 True
8856     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8857     Set feature = InsertComponent("P02a", "ring", transform, False)
8858     Remember "1", feature
8859     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8862     doc.ClearSelection2 True
8863     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8865     doc.ClearSelection2 True
8866     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8867     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8868     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8869     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
8875     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8876     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8878     doc.ClearSelection2 True
8879     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8880     Set feature = InsertComponent("P01a", "block", transform, True)
8881     Remember "0", feature
8882     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8885     doc.ClearSelection2 True
8886     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8887     Set feature = InsertComponent("P02a", "ring", transform, False)
8888     Remember "1", feature
8889     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8892     doc.ClearSelection2 True
8893     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8895     doc.ClearSelection2 True
8896     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8897     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8898     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8899     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
8905     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8908     doc.ClearSelection2 True
8909     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8910     Set feature = InsertComponent("P01a", "block", transform, True)
8911     Remember "0", feature
8912     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8913     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8915     doc.ClearSelection2 True
8916     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8917     Set feature = InsertComponent("P02a", "ring", transform, False)
8918     Remember "1", feature
8919     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8922     doc.ClearSelection2 True
8923     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8925     doc.ClearSelection2 True
8926     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8927     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8928     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
8929     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
8935     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8938     doc.ClearSelection2 True
8939     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8940     Set feature = InsertComponent("P01a", "block", transform, True)
8941     Remember "0", feature
8942     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8945     doc.ClearSelection2 True
8946     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8947     Set feature = InsertComponent("P02a", "ring", transform, False)
8948     Remember "1", feature
8949     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8952     doc.ClearSelection2 True
8953     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8955     doc.ClearSelection2 True
8956     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8957     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8958     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
8959     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
8965     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8966     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8968     doc.ClearSelection2 True
8969     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8970     Set feature = InsertComponent("P03a", "P03a", transform, True)
8971     Remember "0", feature
8972     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8975     doc.ClearSelection2 True
8976     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8977     Set feature = InsertComponent("P16a", "P16a", transform, False)
8978     Remember "1", feature
8979     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8982     doc.ClearSelection2 True
8983     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8985     doc.ClearSelection2 True
8986     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8987     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8988     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8989     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8991     doc.ClearSelection2 True
8992     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8993     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8994     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8995     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9001     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9002     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9004     doc.ClearSelection2 True
9005     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9006     Set feature = InsertComponent("P03a", "P03a", transform, True)
9007     Remember "0", feature
9008     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9011     doc.ClearSelection2 True
9012     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9013     Set feature = InsertComponent("P16a", "P16a", transform, False)
9014     Remember "1", feature
9015     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9018     doc.ClearSelection2 True
9019     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9021     doc.ClearSelection2 True
9022     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9023     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9024     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9025     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9027     doc.ClearSelection2 True
9028     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9029     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9030     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9031     Remember "2", feature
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
9043     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9046     doc.ClearSelection2 True
9047     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9048     Set feature = InsertComponent("P01a", "P01a", transform, True)
9049     Remember "0", feature
9050     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9051     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9053     doc.ClearSelection2 True
9054     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9055     Set feature = InsertComponent("P16a", "P16a", transform, False)
9056     Remember "1", feature
9057     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9060     doc.ClearSelection2 True
9061     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9062     tangentTry = 0
9063     tangentAlign = 1
9064     tangentLog = ""
9065     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9067         doc.ClearSelection2 True
9068         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9069         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9070         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9071         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9072         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9073         If tangentOk Then Exit Do
9074         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9075         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9077         doc.EditUndo2 1
9078         tangentAlign = 1 - tangentAlign
9079         tangentTry = tangentTry + 1
    Loop
9081     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9082     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9083     Remember "2", feature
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
9095     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9098     doc.ClearSelection2 True
9099     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9100     Set feature = InsertComponent("P01a", "P01a", transform, True)
9101     Remember "0", feature
9102     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9105     doc.ClearSelection2 True
9106     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9107     Set feature = InsertComponent("P16a", "P16a", transform, False)
9108     Remember "1", feature
9109     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9112     doc.ClearSelection2 True
9113     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9114     tangentTry = 0
9115     tangentAlign = 0
9116     tangentLog = ""
9117     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9119         doc.ClearSelection2 True
9120         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9121         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9122         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9123         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9124         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9125         If tangentOk Then Exit Do
9126         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9127         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9129         doc.EditUndo2 1
9130         tangentAlign = 1 - tangentAlign
9131         tangentTry = tangentTry + 1
    Loop
9133     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9134     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9135     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9144     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9147     doc.ClearSelection2 True
9148     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9149     Set feature = InsertComponent("P01a", "block", transform, True)
9150     Remember "0", feature
9151     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9154     doc.ClearSelection2 True
9155     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9156     Set feature = InsertComponent("P02a", "ring", transform, False)
9157     Remember "1", feature
9158     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9159     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9161     doc.ClearSelection2 True
9162     Set axis1 = WorldAxis(1, 0, 0)
9163     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9165     doc.ClearSelection2 True
9166     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9168     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9170     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9172     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9174     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9176     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9178     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9179     Remember "2", feature
End Sub

Private Sub Build90()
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
9202     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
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
9222     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9223     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
9229     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9230     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9232     doc.ClearSelection2 True
9233     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9234     Set feature = InsertComponent("P01a", "block", transform, True)
9235     Remember "0", feature
9236     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9239     doc.ClearSelection2 True
9240     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9241     Set feature = InsertComponent("P02a", "ring", transform, False)
9242     Remember "1", feature
9243     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9246     doc.ClearSelection2 True
9247     AddConfigurationState "second", Array("ring"), "master"
9248     Set feature = lastFeature
9249     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9255     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9258     doc.ClearSelection2 True
9259     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9260     Set feature = InsertComponent("P01a", "block", transform, True)
9261     Remember "0", feature
9262     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9265     doc.ClearSelection2 True
9266     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9267     Set feature = InsertComponent("P02a", "ring", transform, False)
9268     Remember "1", feature
9269     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9272     doc.ClearSelection2 True
9273     AddConfigurationState "second", Array("ring"), "second"
9274     Set feature = lastFeature
9275     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
9281     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9284     doc.ClearSelection2 True
9285     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9286     Set feature = InsertComponent("P01a", "block", transform, True)
9287     Remember "0", feature
9288     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9291     doc.ClearSelection2 True
9292     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9293     Set feature = InsertComponent("P02a", "ring", transform, False)
9294     Remember "1", feature
9295     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9298     doc.ClearSelection2 True
9299     AddDisplayStateState "View1", Array("ring"), "Default"
9300     Set feature = lastFeature
9301     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9307     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9310     doc.ClearSelection2 True
9311     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9312     Set feature = InsertComponent("P01a", "block", transform, True)
9313     Remember "0", feature
9314     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9315     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9317     doc.ClearSelection2 True
9318     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9319     Set feature = InsertComponent("P02a", "ring", transform, False)
9320     Remember "1", feature
9321     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9324     doc.ClearSelection2 True
9325     AddDisplayStateState "View1", Array("ring"), "View1"
9326     Set feature = lastFeature
9327     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9334     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9335     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9337     doc.ClearSelection2 True
9338     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9339     Set feature = InsertComponent("P01a", "block", transform, True)
9340     Remember "0", feature
9341     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9344     doc.ClearSelection2 True
9345     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9346     Set feature = InsertComponent("P02a", "ring", transform, False)
9347     Remember "1", feature
9348     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9349     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9351     doc.ClearSelection2 True
9352     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9354     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9356     doc.GraphicsRedraw2
9357     Set feature = lastFeature
9358     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9365     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9368     doc.ClearSelection2 True
9369     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9370     Set feature = InsertComponent("P01a", "block", transform, True)
9371     Remember "0", feature
9372     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9375     doc.ClearSelection2 True
9376     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9377     Set feature = InsertComponent("P02a", "ring", transform, False)
9378     Remember "1", feature
9379     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9382     doc.ClearSelection2 True
9383     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9385     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9387     doc.GraphicsRedraw2
9388     Set feature = lastFeature
9389     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9396     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9399     doc.ClearSelection2 True
9400     StartSketch "XZ", Nothing, 0.0#
9401     p = LocalPoint(0.0#, 0.0#, 0.0#)
9402     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9403     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9405     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9406     EndEntity
9407     Require segment, "Sketch entity creation failed"
9408     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9410     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9412     doc.SketchManager.InsertSketch True
9413     Set feature = NewestFeature()
9414     Remember "axis_circle", feature
9415     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9418     doc.ClearSelection2 True
9419     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9420     Remember "curve", feature
9421     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9424     doc.ClearSelection2 True
9425     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9426     Remember "profile_plane", feature
9427     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9428     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9430     doc.ClearSelection2 True
9431     StartSketchOnFeature Ref("profile_plane")
9432     p = LocalPoint(0.01#, 0.0#, 0.0#)
9433     ProfileCentre p
9434     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9435     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9437     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9438     EndEntity
9439     Require segment, "Sketch entity creation failed"
9440     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9441     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9443     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9445     doc.SketchManager.InsertSketch True
9446     Set feature = NewestFeature()
9447     Remember "profile", feature
9448     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9451     doc.ClearSelection2 True
9452     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9454     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9455     Set feature = Ref("curve")
9456     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9458     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9459     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9466     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9469     doc.ClearSelection2 True
9470     StartSketch "XZ", Nothing, 0.0#
9471     p = LocalPoint(0.0#, 0.0#, 0.0#)
9472     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9473     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9475     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9476     EndEntity
9477     Require segment, "Sketch entity creation failed"
9478     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9480     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9482     doc.SketchManager.InsertSketch True
9483     Set feature = NewestFeature()
9484     Remember "axis_circle", feature
9485     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9488     doc.ClearSelection2 True
9489     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9490     Remember "curve", feature
9491     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9494     doc.ClearSelection2 True
9495     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9496     Remember "profile_plane", feature
9497     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9498     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9500     doc.ClearSelection2 True
9501     StartSketchOnFeature Ref("profile_plane")
9502     p = LocalPoint(0.01#, 0.0#, 0.0#)
9503     ProfileCentre p
9504     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9505     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9507     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9508     EndEntity
9509     Require segment, "Sketch entity creation failed"
9510     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9511     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9513     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9515     doc.SketchManager.InsertSketch True
9516     Set feature = NewestFeature()
9517     Remember "profile", feature
9518     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9521     doc.ClearSelection2 True
9522     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9524     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9525     Set feature = Ref("curve")
9526     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9528     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9529     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9536     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9539     doc.ClearSelection2 True
9540     StartSketch "XZ", Nothing, 0.0#
9541     p = LocalPoint(0.0#, 0.0#, 0.0#)
9542     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9543     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9545     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9546     EndEntity
9547     Require segment, "Sketch entity creation failed"
9548     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9550     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9552     doc.SketchManager.InsertSketch True
9553     Set feature = NewestFeature()
9554     Remember "axis_circle", feature
9555     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9558     doc.ClearSelection2 True
9559     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9560     Remember "curve", feature
9561     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9564     doc.ClearSelection2 True
9565     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9566     Remember "profile_plane", feature
9567     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9570     doc.ClearSelection2 True
9571     StartSketchOnFeature Ref("profile_plane")
9572     p = LocalPoint(0.01#, 0.0#, 0.0#)
9573     ProfileCentre p
9574     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9575     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9577     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9578     EndEntity
9579     Require segment, "Sketch entity creation failed"
9580     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9581     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9583     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9585     doc.SketchManager.InsertSketch True
9586     Set feature = NewestFeature()
9587     Remember "profile", feature
9588     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9591     doc.ClearSelection2 True
9592     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9594     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9595     Set feature = Ref("curve")
9596     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9598     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9599     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9606     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9607     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9609     doc.ClearSelection2 True
9610     StartSketch "XZ", Nothing, 0.0#
9611     p = LocalPoint(0.0#, 0.0#, 0.0#)
9612     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9613     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9615     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9616     EndEntity
9617     Require segment, "Sketch entity creation failed"
9618     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9620     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9622     doc.SketchManager.InsertSketch True
9623     Set feature = NewestFeature()
9624     Remember "axis_circle", feature
9625     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9626     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9628     doc.ClearSelection2 True
9629     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9630     Remember "curve", feature
9631     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9634     doc.ClearSelection2 True
9635     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9636     Remember "profile_plane", feature
9637     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9640     doc.ClearSelection2 True
9641     StartSketchOnFeature Ref("profile_plane")
9642     p = LocalPoint(0.01#, 0.0#, 0.0#)
9643     ProfileCentre p
9644     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9645     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9647     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9648     EndEntity
9649     Require segment, "Sketch entity creation failed"
9650     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9651     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9653     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9655     doc.SketchManager.InsertSketch True
9656     Set feature = NewestFeature()
9657     Remember "profile", feature
9658     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9661     doc.ClearSelection2 True
9662     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9664     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9665     Set feature = Ref("curve")
9666     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9668     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9669     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9676     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9679     doc.ClearSelection2 True
9680     StartSketch "XZ", Nothing, 0.0#
9681     p = LocalPoint(0.0#, 0.0#, 0.0#)
9682     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9683     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9685     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9686     EndEntity
9687     Require segment, "Sketch entity creation failed"
9688     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9690     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9692     doc.SketchManager.InsertSketch True
9693     Set feature = NewestFeature()
9694     Remember "axis_circle", feature
9695     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9698     doc.ClearSelection2 True
9699     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9700     Remember "curve", feature
9701     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9704     doc.ClearSelection2 True
9705     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9706     Remember "profile_plane", feature
9707     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9710     doc.ClearSelection2 True
9711     StartSketchOnFeature Ref("profile_plane")
9712     p = LocalPoint(0.01#, 0.0#, 0.0#)
9713     ProfileCentre p
9714     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9715     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9717     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9718     EndEntity
9719     Require segment, "Sketch entity creation failed"
9720     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9721     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9723     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9725     doc.SketchManager.InsertSketch True
9726     Set feature = NewestFeature()
9727     Remember "profile", feature
9728     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9731     doc.ClearSelection2 True
9732     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9734     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9735     Set feature = Ref("curve")
9736     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9738     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9739     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9746     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9749     doc.ClearSelection2 True
9750     StartSketch "XZ", Nothing, 0.0#
9751     p = LocalPoint(0.0#, 0.0#, 0.0#)
9752     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9753     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9755     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9756     EndEntity
9757     Require segment, "Sketch entity creation failed"
9758     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9760     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9762     doc.SketchManager.InsertSketch True
9763     Set feature = NewestFeature()
9764     Remember "axis_circle", feature
9765     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9768     doc.ClearSelection2 True
9769     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9770     Remember "curve", feature
9771     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9774     doc.ClearSelection2 True
9775     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9776     Remember "profile_plane", feature
9777     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9778     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9780     doc.ClearSelection2 True
9781     StartSketchOnFeature Ref("profile_plane")
9782     p = LocalPoint(0.01#, 0.0#, 0.0#)
9783     ProfileCentre p
9784     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9785     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9787     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9788     EndEntity
9789     Require segment, "Sketch entity creation failed"
9790     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9791     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9793     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9795     doc.SketchManager.InsertSketch True
9796     Set feature = NewestFeature()
9797     Remember "profile", feature
9798     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9801     doc.ClearSelection2 True
9802     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9804     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9805     Set feature = Ref("curve")
9806     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9808     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9809     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9816     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9819     doc.ClearSelection2 True
9820     StartSketch "XZ", Nothing, 0.0#
9821     p = LocalPoint(0.0#, 0.0#, 0.0#)
9822     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9823     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9825     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9826     EndEntity
9827     Require segment, "Sketch entity creation failed"
9828     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9830     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9832     doc.SketchManager.InsertSketch True
9833     Set feature = NewestFeature()
9834     Remember "axis_circle", feature
9835     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
9836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9838     doc.ClearSelection2 True
9839     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9840     Remember "curve", feature
9841     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9842     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9844     doc.ClearSelection2 True
9845     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9846     Remember "profile_plane", feature
9847     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9848     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9850     doc.ClearSelection2 True
9851     StartSketchOnFeature Ref("profile_plane")
9852     p = LocalPoint(0.01#, 0.0#, 0.0#)
9853     ProfileCentre p
9854     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9855     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9857     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9858     EndEntity
9859     Require segment, "Sketch entity creation failed"
9860     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9861     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9863     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9865     doc.SketchManager.InsertSketch True
9866     Set feature = NewestFeature()
9867     Remember "profile", feature
9868     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9871     doc.ClearSelection2 True
9872     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9874     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9875     Set feature = Ref("curve")
9876     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9878     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9879     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9886     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9887     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9889     doc.ClearSelection2 True
9890     StartSketch "XZ", Nothing, 0.0#
9891     p = LocalPoint(0.0#, 0.0#, 0.0#)
9892     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9893     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9895     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9896     EndEntity
9897     Require segment, "Sketch entity creation failed"
9898     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9900     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9902     doc.SketchManager.InsertSketch True
9903     Set feature = NewestFeature()
9904     Remember "axis_circle", feature
9905     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9908     doc.ClearSelection2 True
9909     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
9910     Remember "curve", feature
9911     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9914     doc.ClearSelection2 True
9915     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9916     Remember "profile_plane", feature
9917     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9918     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9920     doc.ClearSelection2 True
9921     StartSketchOnFeature Ref("profile_plane")
9922     p = LocalPoint(0.01#, 0.0#, 0.0#)
9923     ProfileCentre p
9924     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9925     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9927     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9928     EndEntity
9929     Require segment, "Sketch entity creation failed"
9930     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9931     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9933     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9935     doc.SketchManager.InsertSketch True
9936     Set feature = NewestFeature()
9937     Remember "profile", feature
9938     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9941     doc.ClearSelection2 True
9942     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9944     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9945     Set feature = Ref("curve")
9946     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9948     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9949     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9958     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9961     doc.ClearSelection2 True
9962     StartSketch "XZ", Nothing, 0.0#
9963     p = LocalPoint(0.0#, 0.0#, 0.0#)
9964     q = LocalPoint(0.04#, 0.0#, 0.0#)
9965     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9966     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9968     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9969     EndEntity
9970     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9972     segment.ConstructionGeometry = False
9973     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9974     p = LocalPoint(0.04#, 0.0#, 0.0#)
9975     q = LocalPoint(0.04#, 0.0#, 0.005#)
9976     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9977     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9979     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9980     EndEntity
9981     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9983     segment.ConstructionGeometry = False
9984     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9985     p = LocalPoint(0.04#, 0.0#, 0.005#)
9986     q = LocalPoint(0.005#, 0.0#, 0.005#)
9987     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9988     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9990     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9991     EndEntity
9992     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9994     segment.ConstructionGeometry = False
9995     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9996     p = LocalPoint(0.005#, 0.0#, 0.005#)
9997     q = LocalPoint(0.005#, 0.0#, 0.03#)
9998     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9999     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10001     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10002     EndEntity
10003     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10005     segment.ConstructionGeometry = False
10006     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10007     p = LocalPoint(0.005#, 0.0#, 0.03#)
10008     q = LocalPoint(0.0#, 0.0#, 0.03#)
10009     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10010     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10012     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10013     EndEntity
10014     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10016     segment.ConstructionGeometry = False
10017     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10018     p = LocalPoint(0.0#, 0.0#, 0.03#)
10019     q = LocalPoint(0.0#, 0.0#, 0.0#)
10020     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10021     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10023     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10024     EndEntity
10025     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10027     segment.ConstructionGeometry = False
10028     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10030     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10032     doc.SketchManager.InsertSketch True
10033     Set feature = NewestFeature()
10034     Remember "0", feature
10035     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10038     doc.ClearSelection2 True
10039     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10041     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10043     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10044     Remember "1", feature
10045     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10048     doc.ClearSelection2 True
10049     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10050     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10052     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10053     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10058     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10061     doc.ClearSelection2 True
10062     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10063     Set feature = doc
10064     Remember "0", feature
End Sub
