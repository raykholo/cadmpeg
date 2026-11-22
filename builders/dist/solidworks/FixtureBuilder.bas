Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.22.8 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.22.8"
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
139     On Error GoTo Fatal
140     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
142     Set app = Application.SldWorks
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
144     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
145         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
146             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
148             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
152     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
153     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
155     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
157     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
158     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
160     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
162     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
163     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
165     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
167     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
168     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
170     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
172     revision = app.RevisionNumber()
173     pieces = Split(revision, ".")
174     swMajor = CLng(pieces(0))
175     version = CStr(CLng(pieces(0)) + 1992)
176     build = "0"
177     If UBound(pieces) > 0 Then
178         build = pieces(1)
179         For i = 2 To UBound(pieces)
180             build = build & "-" & pieces(i)
        Next i
    End If
183     target = OUTPUT_FOLDER
184     Set fs = CreateObject("Scripting.FileSystemObject")
185     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
188         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
190         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
193     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
195     folder = fs.BuildPath(target, root)
196     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
198     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
199         attempt = attempt + 1
200         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
202         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
205     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
207     oldStep = app.GetUserPreferenceIntegerValue(78)
208     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
210     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
211     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
213     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
214     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
215     Set skipBuilt = CreateObject("Scripting.Dictionary")
216     runBuild = build
217     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
218         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
220         FindBuilt target, root, version, build
221         ResolveSkips folder
    End If
223     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
225         If skipBuilt.Exists(DesignId(i)) Then
226             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
228             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
231     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
233     Set shellApp = CreateObject("WScript.Shell")
234     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
238     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
239     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
240     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
241     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
244     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
245     On Error Resume Next
246     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
247     Resume Cleanup
Cleanup:
249     On Error Resume Next
250     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
252     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
253     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
254     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
256     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
257     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
258     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
260     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
261     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
262     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
264     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
265     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
266     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
268     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
269     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
270     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
279     On Error GoTo Failed
280     Set doc = Nothing
281     Set loadedDocs = Nothing
282     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
283     attemptErrorsSaved = False
284     started = Timer
285     identity = DesignId(index)
286     currentIdentity = identity
287     Set mitigations = CreateObject("Scripting.Dictionary")
288     Set primaryFailures = CreateObject("Scripting.Dictionary")
289     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
290     matrixLogged = False
291     drivenCount = 0
292     Set widthDimension = Nothing
293     apiInputs = "": callInputs = ""
294     stepLabel = identity & ": preflight"
295     status = "failed"
296     files = "[]"
297     currentFolder = folder
298     message = Unsupported(index)
299     If Len(message) = 0 Then message = MissingDependency(index, folder)
300     If Len(message) = 0 Then message = VersionGate(index, major)
301     If major < 26 Then message = "needs SolidWorks 2018+"
302     If Len(message) > 0 Then
303         status = "not_scripted"
304         GoTo Finished
    End If
306     If CandidateCount(index) = 0 Then
307         AttemptDesign index, folder, True
308         status = "ok"
309         files = attemptFiles
    Else
311         RunProbes index, folder, started, status, message, files
    End If
313     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
316     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
317     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
318     status = "failed"
319     files = "[]"
320     Resume Finished
Finished:
322     On Error GoTo ReportFailed
323     priorRows = resultRows
324     If Len(priorRows) > 0 Then priorRows = priorRows & ","
325     GoSub PersistRow
326     On Error GoTo CleanupFailed
327     EndEntity
328     If status <> "ok" Then
329         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
331         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
333         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
335         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
337         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
339         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
341     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
343         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
345         app.CloseDoc doc.GetTitle()
    End If
347     Set doc = Nothing
348     If Not loadedDocs Is Nothing Then
349         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
351             app.CloseDoc CStr(title)
        Next title
    End If
354     Set loadedDocs = Nothing
355     On Error GoTo ReportFailed
356     GoSub PersistRow
357     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
358     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
361     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
362     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
363     status = "failed"
364     files = "[]"
365     GoSub PersistRow
366     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
369     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
371     elapsed = Timer - started
372     If elapsed < 0 Then elapsed = elapsed + 86400#
373     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
377     If CandidateCount(index) > 0 And status <> "not_scripted" Then
378         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
380     resultRow = resultRow & "}"
381     resultRows = priorRows & resultRow
382     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
383     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
388     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
390     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
392     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
394     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
396     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
398     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
400     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
406     i = 1
407     Do While i <= Len(row)
408         c = Mid$(row, i, 1)
409         If c = "{" Then
410             depth = depth + 1
        ElseIf c = "}" Then
412             depth = depth - 1
        ElseIf c = Chr$(34) Then
414             token = ""
415             i = i + 1
416             Do While i <= Len(row)
417                 c = Mid$(row, i, 1)
418                 If c = "\" Then
419                     i = i + 1
420                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
422                     Exit Do
                Else
424                     token = token & c
                End If
426                 i = i + 1
            Loop
428             j = i + 1
429             Do While j <= Len(row) And Mid$(row, j, 1) = " "
430                 j = j + 1
            Loop
432             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
433             If isKey And token = key Then
434                 j = j + 1
435                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
436                     j = j + 1
                Loop
438                 If Mid$(row, j, 1) = Chr$(34) Then
439                     j = j + 1
440                     Do While j <= Len(row)
441                         c = Mid$(row, j, 1)
442                         If c = "\" Then
443                             j = j + 1
444                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
446                             Exit Do
                        Else
448                             JsonRowValue = JsonRowValue & c
                        End If
450                         j = j + 1
                    Loop
                End If
453                 Exit Function
            End If
        End If
456         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
464     Set fs = CreateObject("Scripting.FileSystemObject")
465     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
467     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
469         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
471             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
472                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
474                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
475                 depth = 0: inString = False
476                 For i = 1 To Len(text)
477                     c = Mid$(text, i, 1)
478                     If inString Then
479                         If c = "\" Then
480                             i = i + 1
                        ElseIf c = Chr$(34) Then
482                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
485                         inString = True
                    ElseIf c = "{" Then
487                         depth = depth + 1
488                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
490                         depth = depth - 1
491                         If depth = 0 Then
492                             row = Mid$(text, start, i - start + 1)
493                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
495                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
502     On Error GoTo 0
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
508     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
510         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
512     If found = 0 Then
513         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
514         Exit Sub
    End If
516     Do
517         changed = False
518         For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
520             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
521                 parts = Split(DependencyIds(i), ",")
522                 For k = 0 To UBound(parts)
523                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
525                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
527                         skipBuilt.Remove dependency
528                         rebuilt = rebuilt & " " & dependency
529                         found = found - 1
530                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
536     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
537     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
541     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
546     currentIdentity = identity
547     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
549     If Len(resultRows) > 0 Then resultRows = resultRows & ","
550     resultRows = resultRows & row
551     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
552     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
557     needle = """status"":" & Quote(status) & ",""error"""
558     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
566     identity = currentIdentity
567     matrixLogged = False
568     drivenCount = 0
569     Set widthDimension = Nothing
570     probeNote = ""
571     Set refs = CreateObject("Scripting.Dictionary")
572     Set components = CreateObject("Scripting.Dictionary")
573     Set stateChecks = New Collection
574     Set loadedDocs = New Collection
575     Set lastFeature = Nothing
576     If IsDrawing(index) Then
577         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
579         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
581         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
582         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
583         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
585         loadedDocs.Add model.GetTitle()
    Else
587         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
590     Set doc = app.NewDocument(template, 0, 0#, 0#)
591     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
593     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
595     attemptOldErrors = doc.ShowFeatureErrorDialog
596     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
598     doc.ShowFeatureErrorDialog = False
599     BuildDesign index
600     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
602         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
604     VerifyEquations
605     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
606     Set fs = CreateObject("Scripting.FileSystemObject")
607     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
608     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
609     attemptFiles = "[]"
610     If Not saveResult Then Exit Sub
611     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
613     SaveFile fs.BuildPath(folder, native)
614     If IsDrawing(index) Then
615         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
617         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
619         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
621         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
624     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
626         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
628         app.CloseDoc doc.GetTitle()
629         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
631         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
633     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
639     On Error GoTo Failed
640     helixStartKnown = False
641     AttemptDesign index, folder, saveResult
642     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
645     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
646     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
652     On Error GoTo Failed
653     If doc Is Nothing Then entityModeSaved = False
654     EndEntity
655     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
657         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
659         app.CloseDoc doc.GetTitle()
    End If
661     Set doc = Nothing
662     attemptErrorsSaved = False
663     If Not loadedDocs Is Nothing Then
664         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
666             app.CloseDoc CStr(title)
        Next title
    End If
669     Set loadedDocs = Nothing
670     Exit Sub
Failed:
672     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
673     Set doc = Nothing
674     Set loadedDocs = Nothing
675     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
680     Set fs = CreateObject("Scripting.FileSystemObject")
681     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
683         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
689     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
690     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
691     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
700     count = CandidateCount(index)
701     probesJson = ""
702     probeKept = ""
703     status = "failed"
704     For k = 1 To count
705         itemName = CandidateName(index, k)
706         elapsed = Timer - started
707         If elapsed < 0 Then elapsed = elapsed + 86400#
708         If kept And elapsed > PROBE_SECONDS Then
709             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
710             entry = ProbeEntry(itemName, False, failure, "")
711             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        Else
713             probeCandidate = itemName
714             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
716                 Set mitigations = CreateObject("Scripting.Dictionary")
717                 Set primaryFailures = CreateObject("Scripting.Dictionary")
718                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
720             failure = TryAttempt(index, folder, Not kept)
721             ReleaseAttempt folder
722             probeCandidate = ""
723             If Len(failure) = 0 Then
724                 entry = ProbeEntry(itemName, True, "", probeNote)
725                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
726                 If Not kept Then
727                     kept = True
728                     probeKept = Left$(itemName, 60)
729                     files = attemptFiles
730                     Set keptMitigations = mitigations
731                     Set keptPrimary = primaryFailures
732                     Set keptFallback = fallbackSuccesses
                End If
            Else
735                 entry = ProbeEntry(itemName, False, failure, "")
736                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
737                 If Len(summary) > 0 Then summary = summary & " | "
738                 summary = summary & itemName & ": " & failure
739                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
742         If k <= 20 Then
743             If Len(probesJson) > 0 Then probesJson = probesJson & ","
744             probesJson = probesJson & entry
        End If
    Next k
747     If kept Then
748         status = "ok"
749         Set mitigations = keptMitigations
750         Set primaryFailures = keptPrimary
751         Set fallbackSuccesses = keptFallback
    Else
753         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
760     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
761     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
766     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
768     TryTopologySelect = topology.Select4(appendSelection, data)
769     Exit Function
Failed:
771     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
776     If swMajor < 34 And Not always Then Exit Sub
777     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
778     mitigations(itemName) = mitigations(itemName) + 1
779     If primaryFailed Then
780         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
781         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
782         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
788     For Each itemName In mitigations.Keys
789         If Len(entries) > 0 Then entries = entries & " "
790         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
791         If primaryFailures.Exists(itemName) Then
792             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
795     If Len(entries) = 0 Then entries = "none"
796     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
801     For Each itemName In mitigations.Keys
802         If Len(entries) > 0 Then entries = entries & ","
803         counts = "{""count"":" & CStr(mitigations(itemName))
804         If primaryFailures.Exists(itemName) Then
805             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
807         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
809     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
814     channel = FreeFile
815     Open folder & "\FixtureBuilder.log" For Append As #channel
816     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
819     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
824     Set fs = CreateObject("Scripting.FileSystemObject")
825     If Len(tried) > 0 Then tried = tried & "; "
826     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
828     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
835     Set fs = CreateObject("Scripting.FileSystemObject")
836     Select Case kind
        Case "part"
838             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
840             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
842             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
844     If Len(override) > 0 Then
845         candidate = TryTemplate(override, tried)
846         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
849     defaultTemplate = app.GetUserPreferenceStringValue(preference)
850     If Len(defaultTemplate) > 0 Then
851         candidate = TryTemplate(defaultTemplate, tried)
852         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
855     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
857     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
859     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
861     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
863     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
865     extension = fs.GetExtensionName(filename)
866     For Each folder In Split(folders, ";")
867         folder = Trim$(CStr(folder))
868         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
870             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
871             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
873             match = fs.BuildPath(folder, "*." & extension)
874             If Len(tried) > 0 Then tried = tried & "; "
875             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
877             If fs.FolderExists(folder) Then
878                 match = Dir$(match)
879                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
881                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
882                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
883                     match = Dir$()
                Loop
            End If
        End If
    Next folder
888     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
892     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
898     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
899     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
905     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
907     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
909     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
911     Set manager = doc.Extension.CustomPropertyManager("")
912     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
914         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
916         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
919     configs = doc.GetConfigurationNames()
920     If Not IsEmpty(configs) Then
921         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
923             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
924             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
926                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
928                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
936     text = Replace(text, "\", "\\")
937     text = Replace(text, Chr$(34), "\" & Chr$(34))
938     text = Replace(text, vbCr, "\r")
939     text = Replace(text, vbLf, "\n")
940     text = Replace(text, vbTab, "\t")
941     For code = 0 To 31
942         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
944     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
949     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
950     Set regex = CreateObject("VBScript.RegExp")
951     regex.Global = True
952     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
953     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
958     Set stream = CreateObject("ADODB.Stream")
959     stream.Type = 2
960     stream.Charset = "utf-8"
961     stream.Open
962     stream.WriteText text
963     stream.Position = 0
964     stream.Type = 1
965     stream.Position = 3
966     Set binaryStream = CreateObject("ADODB.Stream")
967     binaryStream.Type = 1
968     binaryStream.Open
969     stream.CopyTo binaryStream
970     binaryStream.SaveToFile path, 2
971     binaryStream.Close
972     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
976     If itemName = "last" Then
977         Set Ref = lastFeature
    Else
979         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
984     Require feature, "Feature API returned no feature"
985     Set lastFeature = feature
986     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
988     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
992     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
996     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1002     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1004     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1006     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1009     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1011     If TypeOf entity Is SldWorks.SketchSegment Then
1012         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1014         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1016         Set topology = entity
1017         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1021             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1022             selected = TryTopologySelect(topology, appendSelection, data)
1023             afterSelect = before
1024             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1026                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1027                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1028                 If Select4Grew(appendSelection, before, afterSelect) Then
1029                     RecordMitigation "select4-false-but-selected", True
1030                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1031                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1036             selected = topology.Select4(appendSelection, data)
        End If
1038         If Not selected Then
1039             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
1040             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1042             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1043                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1045             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1053     If appendSelection Then
1054         Select4Grew = (after = before + 1)
    Else
1056         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1065     If Not appendSelection Then Exit Function
1066     RecordMitigation "multiselect2-append-count", True
1067     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1068     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1069     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1070     If after <> before + 1 Then Exit Function
1071     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1072     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1078     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1079     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1080     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1081     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1088     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1090     bodies = PartDocument(doc).GetBodies2(0, False)
1091     If Not IsEmpty(bodies) Then
1092         For Each body In bodies
1093             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1095                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1098                 entities = body.GetEdges()
            End If
1100             If Not IsEmpty(entities) Then
1101                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1103                     closeFlag = entity.GetClosestPointOn(x, y, z)
1104                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1105                     matches = False
1106                     If distance <= 0.0000001 ^ 2 Then
1107                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1109                             normal = entity.Normal
1110                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1113                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1115                             tangent = curve.Evaluate2(closeFlag(3), 1)
1116                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1117                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1120                     If matches Then
1121                         count = count + 1
1122                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1128     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1134     doc.ClearSelection2 True
1135     If Not face Is Nothing Then
1136         sketchPlane = "face"
1137         Pick face, False, 0
    Else
1139         sketchPlane = plane
1140         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1142         Set feature = doc.FirstFeature()
1143         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1145             If feature.GetTypeName2() = "RefPlane" Then
1146                 If count = wanted Then Exit Do
1147                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1150             Set feature = feature.GetNextFeature()
        Loop
1152         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1154         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1155         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1157             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1158             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1160             doc.ClearSelection2 True
1161             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1163             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1167     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1169     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1174     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1176     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1177     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1178     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1180     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1182     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1183     Require active, "Assembly activation failed"
1184     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1186     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1187     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1189     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1190     Set components(itemName) = component
1191     Ground component, grounded
1192     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1197     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1199     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1200     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1202         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1205         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1211     Set assemblyDoc = doc
1212     On Error GoTo Failed
1213     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1215     Set doc = component.GetModelDoc2()
1216     Require doc, "Component model is not loaded"
1217     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1218     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1220     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1221     Require ComponentGeom, "Component entity mapping failed"
1222     Exit Function
Failed:
1224     message = "(line " & CStr(Erl) & "): " & Err.Description
1225     Set doc = assemblyDoc
1226     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1234     If Left$(probeCandidate, 4) <> "face" Then
1235         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1236         Exit Function
    End If
1238     Set assemblyDoc = doc
1239     On Error GoTo Failed
1240     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1242     Set doc = component.GetModelDoc2()
1243     Require doc, "Component model is not loaded"
1244     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1245     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1247     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1249     faces = edge.GetTwoAdjacentFaces2()
1250     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1251     For i = LBound(faces) To UBound(faces)
1252         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1254         normal = face.Normal
1255         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1257         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1258             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1259             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1261                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1262                 Exit For
            End If
        End If
    Next i
1266     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1267     Exit Function
Failed:
1269     message = "(line " & CStr(Erl) & "): " & Err.Description
1270     Set doc = assemblyDoc
1271     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1276     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1280     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1286     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1287     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1291         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1293         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1294         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1295         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1296         upper = 0#
1297         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1299         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1300         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1303     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1304     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1314     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1316     bodies = PartDocument(doc).GetBodies2(0, False)
1317     If Not IsEmpty(bodies) Then
1318         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1320             entities = body.GetFaces()
1321             If Not IsEmpty(entities) Then
1322                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1324                     closeFlag = entity.GetClosestPointOn(x, y, z)
1325                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1327                         Set surface = entity.GetSurface()
1328                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1330                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1332                                 params = surface.CylinderParams
1333                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1334                                 If length > 0 Then
1335                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1336                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1337                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1338                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1339                                     If size > 0.000000001 Then
1340                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1341                                             count = count + 1
1342                                             Set CylinderFace = entity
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
1353     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1358     Set assemblyDoc = doc
1359     On Error GoTo Failed
1360     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1362     Set doc = component.GetModelDoc2()
1363     Require doc, "Component model is not loaded"
1364     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1365     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1367     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1368     Require ComponentCylinderGeom, "Component entity mapping failed"
1369     Exit Function
Failed:
1371     message = "(line " & CStr(Erl) & "): " & Err.Description
1372     Set doc = assemblyDoc
1373     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1382     box = component.GetBox(False, False)
1383     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1384     If nx <> 0 Then
1385         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1387         index = 1: sign = ny: plane = py
    Else
1389         index = 2: sign = nz: plane = pz
    End If
1391     a = sign * (box(index) - plane)
1392     b = sign * (box(index + 3) - plane)
1393     low = a: high = b
1394     If b < a Then
1395         low = b: high = a
    End If
1397     centre = (low + high) / 2
1398     If wantOutside Then
1399         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1401         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1403     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1410     Set surface = entity.GetSurface()
1411     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1413     params = surface.CylinderParams
1414     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1415     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1420     For Each item In values
1421         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1427     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1429     For Each key In components.Keys
1430         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1432         map(CStr(key)) = CStr(component.Name2)
    Next key
1434     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1445     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1446         RecordMitigation "showconfiguration-already-active", False, True
1447         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1450     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1452     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1453     If nowActive = configName Then
1454         If Not shown Then
1455             RecordMitigation "showconfiguration-false-but-active", True, True
1456             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1458         Exit Sub
    End If
1460     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1469     Set configManager = doc.ConfigurationManager
1470     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1472     existing = doc.GetConfigurationNames()
1473     If Not IsEmpty(existing) Then
1474         For Each item In existing
1475             If Len(names) > 0 Then names = names & ", "
1476             names = names & CStr(item)
1477             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1481     Set config = configManager.ActiveConfiguration
1482     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1484     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1487     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1488     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1490     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1492     If config.Name <> configName Then
1493         RecordMitigation "configuration-activate-after-add", True, True
1494         ActivateConfiguration doc, configName, "the new configuration"
1495         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1497     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1500         instance = CStr(components(CStr(item)).Name2)
1501         statuses = ""
1502         For attempt = 0 To 1
1503             If attempt = 1 Then
1504                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1506                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1509             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1511             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1512             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1513             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1515             status = component.SetSuppression2(0)
1516             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1517             If status = swSuppressionChangeOk Then
1518                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1519                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1520                 Exit For
            End If
        Next attempt
1523         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1525     wanted = master
1526     If requestedActive <> "master" Then wanted = configName
1527     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1529     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1531     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1532     Set entry = CreateObject("Scripting.Dictionary")
1533     entry("kind") = "configuration"
1534     entry("master") = master
1535     entry("name") = configName
1536     entry("active") = wanted
1537     entry("targets") = targets
1538     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1540     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1548     Set configManager = doc.ConfigurationManager
1549     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1551     Set config = configManager.ActiveConfiguration
1552     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1554     states = config.GetDisplayStates()
1555     If Not IsEmpty(states) Then
1556         For Each item In states
1557             If Len(names) > 0 Then names = names & ", "
1558             names = names & CStr(item)
1559             defaultState = CStr(item)
1560             count = count + 1
        Next item
    End If
1563     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1564     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1566     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1568     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1569     For Each item In targets
1570         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1572         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1574         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1576             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1578             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1580             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1581             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1584     wanted = defaultState
1585     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1587     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1588     Set entry = CreateObject("Scripting.Dictionary")
1589     entry("kind") = "display_state"
1590     entry("default") = defaultState
1591     entry("name") = stateName
1592     entry("active") = wanted
1593     entry("targets") = targets
1594     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1596     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1601     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1603     everyComponent = AssemblyDocument(model).GetComponents(True)
1604     If Not IsEmpty(everyComponent) Then
1605         For Each item In everyComponent
1606             Set component = item
    stepLabel = currentIdentity & ": Name2"
1608             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1611     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1619     existing = model.GetConfigurationNames()
1620     For Each item In existing
1621         If Len(names) > 0 Then names = names & ", "
1622         names = names & CStr(item)
1623         count = count + 1
1624         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1626     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1628     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1630     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1632     active = config.Name
1633     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1634     Set instanceMap = entry("components")
1635     For Each item In existing
1636         ActivateConfiguration model, CStr(item), "saved configuration"
1637         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1639         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1641             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1642             Set component = parts(CStr(instanceMap(label)))
1643             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1645             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1648     ActivateConfiguration model, active, "saved configuration (reactivating)"
1649     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1654     Set parts = SavedComponents(model)
1655     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1657     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1659         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1660         Set component = parts(CStr(instanceMap(label)))
1661         expected = swComponentVisible
1662         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1664         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1672     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1674     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1676     states = config.GetDisplayStates()
1677     For Each item In states
1678         If Len(names) > 0 Then names = names & ", "
1679         names = names & CStr(item)
1680         count = count + 1
1681         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1683     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1685     CheckVisibility model, entry, CStr(entry("active"))
1686     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1688         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1689         CheckVisibility model, entry, CStr(item)
    Next item
1691     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1698     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1699     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1700     Require model, "The saved assembly could not be reopened to read its states back"
1701     On Error GoTo Failed
1702     For Each entry In stateChecks
1703         If Len(report) > 0 Then report = report & "; "
1704         If CStr(entry("kind")) = "configuration" Then
1705             report = report & ReadBackConfiguration(model, entry)
        Else
1707             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1711     app.CloseDoc model.GetTitle()
1712     CheckSavedStates = "saved file read back: " & report
1713     Exit Function
Failed:
1715     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1717     app.CloseDoc model.GetTitle()
1718     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1723     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1725     Set feature = doc.FirstFeature()
1726     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1728         If feature.GetTypeName2() = "RefPlane" Then
1729             If count = wanted Then Exit Do
1730             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1733         Set feature = feature.GetNextFeature()
    Loop
1735     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1737     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1739     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1740     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1742         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1743         Require feature, "Reference plane failed"
1744         Set feature = NewestFeature()
    End If
1746     Require feature, "Reference plane failed"
1747     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1753     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1755     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1757     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1758     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1760     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1762     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1764     doc.ClearSelection2 True
1765     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1767     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1768     Set WorldAxis = NewestFeature()
1769     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1775     Set vertex = edge.GetStartVertex()
1776     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1778     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1780     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1781     For i = 0 To 1
1782         Set vertex = vertices(i)
1783         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1785         point = vertex.GetPoint()
1786         If PointDistance(point, startPoint) <= 0.0000001 Then
1787             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1789             radii(i) = endRadius
        Else
1791             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1794     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1795     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1799     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1805     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1806     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1808     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1813     ReDim result(LBound(values) To UBound(values))
1814     For i = LBound(values) To UBound(values)
1815         result(i) = CDbl(values(i))
    Next i
1817     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1822     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1824     Set point = app.GetMathUtility().CreatePoint(coordinates)
1825     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1827     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1829     Set point = point.MultiplyTransform(sketchTransform)
1830     Require point, "Math point transform failed"
1831     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1834         values = point.ArrayData
1835         RecordMitigation "arraydata-copy-always"
1836         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1837             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1839             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1843         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1854     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1855     matrix = TransformValues(sketchTransform)
1856     If Not MatrixUsable(matrix) Then Exit Function
1857     localValues = MatrixPoint(matrix, x, y, z)
1858     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1859     RecordMitigation "localpoint-arraydata-mismatch"
1860     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1863     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1872     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1873     If planar Then
1874         mapped = PlaneMap(x, y, z)
1875         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1876             RecoverLocalPoint = mapped
1877             Exit Function
        End If
    End If
1880     RecordMitigation "localpoint-zero-detected"
1881     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1882     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1883     If Not matrixLogged Then
1884         If IsArray(matrix) Then
1885             note = note & " matrix=" & NumberList(matrix)
        Else
1887             note = note & " matrix=unavailable"
        End If
1889         matrixLogged = True
    End If
1891     If MatrixUsable(matrix) Then
1892         localValues = MatrixPoint(matrix, x, y, z)
1893         If planar Then
1894             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1895                 RecordMitigation "localpoint-matrix-mismatch"
1896                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1897                 localValues = Empty
            End If
        End If
1900         If IsArray(localValues) Then
1901             RecordMitigation "localpoint-matrix"
1902             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1903             RecoverLocalPoint = localValues
1904             Exit Function
        End If
    End If
1907     If planar Then
1908         RecordMitigation "localpoint-planemap"
1909         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1910         RecoverLocalPoint = mapped
1911         Exit Function
    End If
1913     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1914     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1920     On Error GoTo Failed
1921     TransformValues = sketchTransform.ArrayData
1922     Exit Function
Failed:
1924     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1930     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1940     If Not IsArray(matrix) Then Exit Function
1941     first = LBound(matrix)
1942     If UBound(matrix) - first < 12 Then Exit Function
1943     For i = 0 To 12
1944         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1946     For i = 0 To 2
1947         For j = 0 To 2
1948             dot = 0#
1949             For k = 0 To 2
1950                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1952             expected = 0#
1953             If i = j Then expected = 1#
1954             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1957     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1963     first = LBound(matrix)
1964     scaleFactor = CDbl(matrix(first + 12))
1965     For j = 0 To 2
1966         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1968     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1973     For i = LBound(values) To UBound(values)
1974         If i > LBound(values) Then text = text & ","
1975         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1977     NumberList = text
End Function

Private Sub BeginEntity()
1981     If swMajor < 34 Then Exit Sub
1982     oldAddToDB = doc.SketchManager.AddToDB
1983     entityModeSaved = True
1984     doc.SketchManager.AddToDB = True
1985     RecordMitigation "addtodb-always"
1986     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1990     If Not entityModeSaved Then Exit Sub
1991     doc.SketchManager.AddToDB = oldAddToDB
1992     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1998     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2000     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2002     Set display = doc.AddDimension2(x, y, z)
2003     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2005     Set value = display.GetDimension2(0)
2006     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2008     value.SystemValue = size
2009     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2016     Set equations = doc.GetEquationMgr()
2017     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2019     index = equations.Add2(equations.GetCount(), text, True)
2020     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2026     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2028     text = """" & target.FullName & """ = " & rightSide
2029     AddEquation text
2030     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2031     Set drivenDimensions(drivenCount) = target
2032     drivenExpected(drivenCount) = expected
2033     drivenLabels(drivenCount) = label & ": " & text
2034     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2039     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2041         measured = drivenDimensions(i).SystemValue
2042         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2050     Set feature = doc.FeatureByPositionReverse(0)
2051     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2053         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2055     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2061     Set feature = doc.FirstFeature()
2062     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2064         If feature.GetTypeName2() = wanted Then
2065             Set FindFeature = feature
2066             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2069         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2075     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2076     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
2082     bodies = SolidBodies()
2083     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2085         properties = body.GetMassProperties(1#)
2086         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2088     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2094     bodies = SolidBodies()
2095     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2097         properties = body.GetMassProperties(1#)
2098         total = total + CDbl(properties(LBound(properties) + 3))
2099         For i = 0 To 2
2100             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2103     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2104     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2111     direction(axisIndex) = side
2112     bodies = SolidBodies()
2113     first = True
2114     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2116         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2117         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2122         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2123         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2129     measured = MeasuredVolume()
2130     tolerance = 0.0001 * Abs(expected)
2131     If tolerance < 0.05 Then tolerance = 0.05
2132     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2133     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2138     measured = MeasuredExtreme(axisIndex, side)
2139     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2140     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2141     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2146     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2147     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2148     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2153     Set feature = FindFeature("SheetMetal")
2154     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2156     Set sheetData = feature.GetDefinition()
2157     Require sheetData, "Sheet-Metal feature data unavailable"
2158     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2163             Set allowance = sheetData.GetCustomBendAllowance()
2164             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2166             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2168             measured = allowance.KFactor
    End Select
2170     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2171     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2175     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2176     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2182     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2184         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2185         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2187         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2189         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2192     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2194     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2195     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2205     baseRoute = ""
2206     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2207     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2208     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2210     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2211     If Not feature Is Nothing Then
2212         baseRoute = "insert"
2213         Set BaseFlangeFeature = feature
2214         Exit Function
    End If
2216     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2220     RecordMitigation "baseflange-doc-example", True, True
2221     PrepareBaseFlange profileFeature, kFactor, False
2222     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2224     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2225     If Not feature Is Nothing Then
2226         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2228         Set sheet = FindFeature("SheetMetal")
2229         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2231         Set sheetData = sheet.GetDefinition()
2232         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2234         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2236         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2238         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2240         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2242         sheetData.ReleaseSelectionAccess
2243         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2244         baseRoute = "insert"
2245         Set BaseFlangeFeature = feature
2246         Exit Function
    End If
2248     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2250     RecordMitigation "baseflange-featuredata", True, True
2251     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2252     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2254     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2255     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2257     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2259     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2262     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2264         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2266         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2269         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2272     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2274     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2276     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2278     Set feature = doc.FeatureManager.CreateFeature(baseData)
2279     If Not feature Is Nothing Then
2280         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2281         baseRoute = "featuredata"
2282         Set BaseFlangeFeature = feature
2283         Exit Function
    End If
2285     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2286     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2292     Set flange = FindFeature("SMBaseFlange")
2293     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2295     Set baseFlangeData = flange.GetDefinition()
2296     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2298     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2299     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2301         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2303         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2306         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2308         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2311     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2313     baseFlangeData.ReleaseSelectionAccess
2314     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2315     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2320     near = MeasuredExtreme(axisIndex, -side)
2321     far = MeasuredExtreme(axisIndex, side)
2322     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2323         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2325         BaseFlangeSide = "wrong"
    Else
2327         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2332     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2337     doc.EditUndo2 1
2338     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2347     Set profileFeature = lastFeature
2348     Require profileFeature, "Base flange profileFeature sketch missing"
2349     origin = planeOffset * 1000#
2350     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2352     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2353     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2354     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2355     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2357         RecordMitigation "baseflange-thicken-reverse", True, True
2358         BaseFlangeUndo
2359         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2360         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2361         If verdict = "ok" Then
2362             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2364             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2367             RecordMitigation "baseflange-reverse-direction", True, True
2368             BaseFlangeUndo
2369             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2370             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2371             If verdict = "ok" Then
2372                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2374                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2377                 RecordMitigation "baseflange-modify-reverse", True, True
2378                 BaseFlangeUndo
2379                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2380                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2381                 For Each member In Array("ReverseThickness", "ReverseDirection")
2382                     If verdict = "ok" Then Exit For
2383                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2384                     FlipBuiltBaseFlange CStr(member), tried
2385                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2386                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2387                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2388                         FlipBuiltBaseFlange CStr(member), tried
2389                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2392                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2393                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2397     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2398     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2407     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2409     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2410     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2412     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2414     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2416     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2418     Set profileSketch = doc.SketchManager.ActiveSketch
2419     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2421     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2422     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2423     If IsArray(spanStart) Then
2424         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2425         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2426         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2430         doc.ClearSelection2 True
2431         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2433         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2435         segments = profileSketch.GetSketchSegments()
2436         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2437         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2439         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2441         Set endPoint = profileLine.GetEndPoint2()
2442         Require startPoint, "Converted flange edge has no start point"
2443         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2445         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2447         pb = Array(endPoint.X, endPoint.Y, 0#)
2448         count = 4
    End If
2450     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2451     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2452     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2453     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2454     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2455     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2456     For i = 0 To count - 2
2457         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2458         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2460         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2461         EndEntity
2462         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2465     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2467     doc.SketchManager.InsertSketch True
2468     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2472     Set flangeEdges(0) = edge
2473     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2474     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2482     ReDim edges(count - 1)
2483     ReDim sketches(count - 1)
2484     For i = 0 To count - 1
2485         Set edges(i) = flangeEdges(i)
2486         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2489     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2490     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2491     edgeList = edges
2492     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2494     result = flangeData.AddEdges(edgeList, sketchList)
2495     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2497     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2499     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2501     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2503     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2505     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2507     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2509     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2511     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2513     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2515     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2516     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2518         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2520         flangeData.UseReliefRatio = (reliefMode = 1)
2521         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2523             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2526             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2528             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2532     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2533     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2535     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2536     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2538     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2539     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2540         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2542     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2548     If reliefType = swCornerCircularRelief Then
2549         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2551         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2553         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2555         kept = cornerItem.SlotLength
    Else
2557         Exit Sub
    End If
2559     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2566     lengthMode = probeCandidate
2567     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2568     MultiEdgeLength = height
2569     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2570     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2571     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2581     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2583     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2585     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2586     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2588     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2590     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2591     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2595         RecordMitigation "corner-relief-body-scope", True, True
2596         bodyList = SolidBodies()
2597         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2598         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2600         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2602         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2603         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2604         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2605         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2607         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2608         If reliefError = swCornerReliefError_InvalidBody Then
2609             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2611             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2612             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2614             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2616         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2618     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2619     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2620     For index = LBound(corners) To UBound(corners)
2621         Set cornerItem = corners(index)
2622         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2624             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2626             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2628             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2633     For index = LBound(corners) To UBound(corners)
2634         Set cornerItem = corners(index)
2635         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2638     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2639     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2640     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2650     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2652     b = edge.GetEndVertex().GetPoint()
2653     length = PointDistance(a, b)
2654     If kind = "width" Then
2655         If PointDistance(corner, b) < 0.000000001 Then
2656             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2658             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2660         startAt = firstValue: endAt = firstValue + secondValue
    Else
2662         k = 0
2663         For i = 1 To 2
2664             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2666         If b(k) < a(k) Then
2667             swap = a: a = b: b = swap
        End If
2669         startAt = firstValue: endAt = length - secondValue
    End If
2671     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2672     For i = 0 To 2
2673         unit(i) = (b(i) - a(i)) / length
2674         startPoint(i) = a(i) + unit(i) * startAt
2675         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2677     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2684     first = LBound(matrix)
2685     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2686     length = Sqr(du * du + dv * dv)
2687     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2688     nu = -dv / length: nv = du / length
2689     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2690     If component * side < 0 Then
2691         nu = -nu: nv = -nv: component = -component
    End If
2693     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2694     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2705     candidate = probeCandidate
2706     If Len(candidate) = 0 Then candidate = "reverse-false"
2707     reverseSide = (Right$(candidate, 12) = "reverse-true")
2708     before = MeasuredExtreme(hemAxis, 1)
2709     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2710     target(0) = x: target(1) = y: target(2) = z
2711     If Left$(candidate, 15) = "edge-other-face" Then
2712         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2715     doc.ClearSelection2 True
2716     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2717     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2719     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2720     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2722     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2723     after = MeasuredExtreme(hemAxis, 1)
2724     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2725     added = volumeAfter - volumeBefore
2726     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2727     If added < 0.001 Then
2728         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2729         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2731     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2732     middle = before - thickness * 1000# / 2#
2733     delta = centroid - middle
2734     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2735     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2736     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2737     probeNote = noteText
2738     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2743     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2744     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2745         RecordMitigation "hem-edge-at-flange-top", False, True
2746         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2751     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2761     matrix = view.ModelToViewTransform.ArrayData
2762     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2763     first = LBound(matrix)
2764     For i = 0 To 5
2765         ones = 0
2766         zeros = 0
2767         For j = 0 To 2
2768             If i < 3 Then
2769                 value = CDbl(matrix(first + 3 * i + j))
            Else
2771                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2773             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2774             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2776         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2778     For i = 0 To 2
2779         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2786     first = LBound(matrix)
2787     For j = 0 To 2
2788         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2790     For i = 0 To 2
2791         For j = 0 To 2
2792             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2795     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2799     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2807     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2812     For i = 0 To 2
2813         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2815     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2821     stored = record(key)
2822     If convert = 0 Then
2823         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2825         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2836     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2838     matrix = view.ModelToViewTransform.ArrayData
2839     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2841     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2842     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2843     Set found = New Collection
2844     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2846         Set curve = entity.GetCurve()
2847         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2849             If curve.IsLine() Then
2850                 Set record = CreateObject("Scripting.Dictionary")
2851                 record("kind") = "line"
2852                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2854                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2856                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2858                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2861                 parameters = curve.CircleParams
2862                 Set record = CreateObject("Scripting.Dictionary")
2863                 record("kind") = "circle"
2864                 Set record("entity") = entity
2865                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2867                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2872     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2873     chosen = -1
2874     For convert = 0 To 1
2875         ok = True
2876         For Each record In found
2877             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2878             If record("kind") = "line" Then
2879                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2882         If ok Then
2883             chosen = convert
2884             Exit For
        End If
    Next convert
2887     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2888     spaceName = IIf(chosen = 0, "model", "view")
2889     For Each record In found
2890         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2891         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2893     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2899     For Each record In records
2900         If record("kind") = "line" Then
2901             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2902                 Set PlanSingle = record
2903                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2912     For Each record In records
2913         If record("kind") = "circle" Then
2914             If NearFlat(record("a"), point) Then
2915                 Set PlanReference = record
2916                 Exit Function
            End If
        End If
    Next record
2920     For Each record In records
2921         If record("kind") = "line" Then
2922             a = record("a")
2923             b = record("b")
2924             runX = b(0) - a(0)
2925             runY = b(1) - a(1)
2926             size = Sqr(runX * runX + runY * runY)
2927             If size > 0.000000001 Then
2928                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2929                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2930                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2931                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2932                         Set PlanReference = record
2933                         Exit Function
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
2945     dx = second(0) - first(0)
2946     dy = second(1) - first(1)
2947     length = Sqr(dx * dx + dy * dy)
2948     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2949     Set lineRecord = PlanSingle(records, first, second)
2950     If Not lineRecord Is Nothing Then
2951         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2953         DimensionPlan.Add lineRecord
2954         Exit Function
    End If
2956     Set one = PlanReference(records, first, dx / length, dy / length)
2957     Set two = PlanReference(records, second, dx / length, dy / length)
2958     If one Is Nothing Or two Is Nothing Then Exit Function
2959     If one Is two Then Exit Function
2960     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2962     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2964     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2968     On Error GoTo Failed
2969     Pick entity, appendSelection, 0
2970     TryPick = True
2971     Exit Function
Failed:
2973     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2980     doc.ClearSelection2 True
2981     If source Is Nothing Then
2982         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2984         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2987         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2989         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2991         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2993     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2995     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2997     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2998         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3000         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3002         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3004         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3005         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3007     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3013     For Each record In plan
3014         If Len(kinds) > 0 Then kinds = kinds & "+"
3015         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3018     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3020     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3022     doc.ClearSelection2 True
3023     Set pickView = view
3024     i = 0
3025     For Each record In plan
3026         If Not TryPick(record("entity"), i > 0) Then
3027             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3029             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3030             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3032         i = i + 1
    Next record
3034     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3036     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3038     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3040     Set display = doc.AddDimension2(textX, textY, 0#)
3041     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3043     Set dimensionValue = display.GetDimension2(0)
3044     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3046     measured = dimensionValue.SystemValue / 0.001
3047     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3049     doc.ClearSelection2 True
3050     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3056     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3058     Set view = drawingInterface.GetFirstView()
3059     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3061         Set display = view.GetFirstDisplayDimension5()
3062         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3064             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3065             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3067             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3069             If seen.Exists(key) Then
3070                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3073                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3076             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3079         Set view = view.GetNextView()
    Loop
3081     For i = LBound(expected) To UBound(expected)
3082         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3084         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3085         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3087             seen.Remove key
        Else
3089             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3093     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3094     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3105     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3107     Set sheetObject = drawingInterface.GetCurrentSheet()
3108     Require sheetObject, "The new drawing has no current sheet"
3109     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3111     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3112     labels = Array("base", "vertical", "beside")
3113     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3114     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3115     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3116     For k = 0 To 2
3117         Set activeView = views(k)
3118         axes(k) = ViewDrop(activeView)
3119         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3121         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3123     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3124     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3125     ReDim expected(UBound(dims))
3126     For index = 0 To UBound(dims)
3127         dimensionItem = dims(index)
3128         expected(index) = CDbl(dimensionItem(0))
3129         chosenView = -1
3130         For k = 0 To 2
3131             If Not cacheDone(k) Then
3132                 Set activeView = views(k)
3133                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3134                 cacheDone(k) = True
            End If
3136             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3137             If Not plan Is Nothing Then
3138                 chosenView = k
3139                 Exit For
            End If
        Next k
3142         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3143         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3145         outline = activeView.GetOutline()
3146         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3147         text = ""
    stepLabel = currentIdentity & ": Count"
3149         For k = 0 To plan.Count - 1
3150             If k > 0 Then text = text & " + "
3151             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3154         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3156     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3163     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3165     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3166     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3168     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3169     If Err.Number = 0 Then SaveFile path
3170     failureNumber = Err.Number
3171     failure = Err.Description
3172     failingStep = stepLabel
3173     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3175     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3176     stepLabel = failingStep
3177     On Error GoTo 0
3178     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3179     stepLabel = currentIdentity & ": DXF file check"
3180     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3182     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3184     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3186     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3191     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3192     Set BreakCornerFeature = NewestFeature()
3193     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3195     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3201     Set FoldedFlatPattern = FindFeature("FlatPattern")
3202     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3204     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3205     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3206     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3218     along = distance: across = distance * Tan(angle)
3219     If wantFlipped Then
3220         wanted = across: other = along
    Else
3222         wanted = along: other = across
    End If
3224     flipBit = wantFlipped
3225     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3227         doc.ClearSelection2 True
3228         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3229         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3231         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3232         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3233         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3235         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3236         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3237         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3238         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3239         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3241         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3243         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3245         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3246         flipBit = Not flipBit
    Next attempt
3248     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3249     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3256     RecordMitigation "fillet3-variable-doc-example", True, True
3257     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3259     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3261         doc.ClearSelection2 True
3262         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3265     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3266     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3277     RecordMitigation "fillet-variable-featuredata", True, True
3278     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3279     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3280     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3282     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3284     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3285     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3287     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3288     Set edgeArray(0) = edge
3289     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3291     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3293     count = filletData.FilletItemsCount
3294     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3296         RecordMitigation "fillet-variable-access-selections", True, True
3297         firstCount = count
3298         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3299         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3301         accessed = filletData.AccessSelections(doc, Nothing)
3302         failureNumber = Err.Number
3303         failure = Err.Description
3304         Err.Clear
3305         On Error GoTo 0
3306         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3310             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3311             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3313         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3315         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3317         count = filletData.FilletItemsCount
3318         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3320             If accessed Then filletData.ReleaseSelectionAccess
3321             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3323         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3326     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3328     Set ends(1) = edge.GetEndVertex()
3329     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3331         Set filletItem = filletData.GetFilletItemAtIndex(index)
3332         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3333         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3335         point = filletItem.GetPoint()
3336         failure = Err.Description
3337         If Err.Number <> 0 Then point = Empty
3338         Err.Clear
3339         On Error GoTo 0
3340         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3341         matched = -1
3342         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3344             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3346         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3347         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3348         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3350         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3353     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3355     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3356     If VariableFilletFeatureData Is Nothing Then
3357         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3359         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 11 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin). Every route of the rounds 3-8 died at
    ' ISimpleFilletFeatureData2.AccessSelections on SolidWorks 2026; these avoid it, or call it on the feature's own data.
    Dim filletData As Object, feature As Object, afterData As Object, edgeArray(0) As Object, edgeList As Variant
    Dim options As Long, count As Long, accessed As Boolean, modified As Boolean, chosen As String, failure As String, failureNumber As Long
    Dim startRadius As Double, endRadius As Double, typeText As String
3369     chosen = probeCandidate
3370     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3371     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius))
3372     Set edgeArray(0) = edge
3373     edgeList = edgeArray
3374     If chosen = "fillet3-no-uniform-flag" Or chosen = "featurefillet-newer-api" Then
        ' Options Propagate|AttachEdges|KeepFeatures (193): UniformRadius (2, in the doc example route) is for constant radii.
3376         options = 1 Or 64 Or 128 Or straight
3377         Pick edge, False, 1
3378         callInputs = callInputs & " options=" & CStr(options) & " R1(m)=" & NumberList(Array(startRadius))
3379         If chosen = "fillet3-no-uniform-flag" Then
    stepLabel = currentIdentity & ": FeatureFillet3"
3381             Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
        Else
    stepLabel = currentIdentity & ": FeatureFillet"
3384             Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, radii, Empty, Empty)
        End If
3386         probeNote = chosen & ": options " & CStr(options) & ", Ftyp VariableRadius, " & IIf(feature Is Nothing, "no feature", "a feature")
3387         Set VariableFilletCandidate = feature
3388         Exit Function
    End If
3390     If chosen = "featuredata-no-access" Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3392         Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3393         If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3395         If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
    stepLabel = currentIdentity & ": IsMultipleRadius"
3397         filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": DefaultRadius"
3399         filletData.DefaultRadius = startRadius
    stepLabel = currentIdentity & ": Edges"
3401         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3403         count = filletData.FilletItemsCount
3404         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " after Edges, no AccessSelections"
3405         If count <> 2 Then Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge without AccessSelections; two end-vertex items expected (" & callInputs & ")"
3406         AssignFilletRadii filletData, edge, startRadius, endRadius
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3408         Set feature = doc.FeatureManager.CreateFeature(filletData)
3409         probeNote = "featuredata-no-access: " & callInputs
3410         Set VariableFilletCandidate = feature
3411         Exit Function
    End If
    ' constant-then-modify[-access]: the constant fillet that works on this revision, edited into a variable radius one.
3414     Pick edge, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3416     Set feature = doc.FeatureManager.FeatureFillet3(195, startRadius, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
3417     If feature Is Nothing Then Err.Raise 5, , "The constant fillet that the edit starts from returned no feature" & SelectionSummary()
    stepLabel = currentIdentity & ": GetDefinition"
3419     Set filletData = feature.GetDefinition()
3420     If filletData Is Nothing Then Err.Raise 5, , "IFeature.GetDefinition of the constant fillet returned nothing: " & callInputs
3421     If Right$(chosen, 7) = "-access" Then
3422         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3424         accessed = filletData.AccessSelections(doc, Nothing)
3425         failureNumber = Err.Number
3426         failure = Err.Description
3427         Err.Clear
3428         On Error GoTo 0
3429         If failureNumber <> 0 Then Err.Raise 5, , "ISimpleFilletFeatureData2.AccessSelections on the constant fillet failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ (" & callInputs & ")"
3430         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    End If
    stepLabel = currentIdentity & ": Initialize"
3433     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) on the constant fillet returned False: " & callInputs
    stepLabel = currentIdentity & ": IsMultipleRadius"
3435     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": DefaultRadius"
3437     filletData.DefaultRadius = startRadius
    stepLabel = currentIdentity & ": FilletItemsCount"
3439     count = filletData.FilletItemsCount
3440     callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " after Initialize(VariableRadius)"
3441     If count = 2 Then
3442         AssignFilletRadii filletData, edge, startRadius, endRadius
    Else
3444         callInputs = callInputs & " (vertex radii not set: two end-vertex items expected)"
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
3447     modified = feature.ModifyDefinition(filletData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3449     If accessed Then filletData.ReleaseSelectionAccess
3450     If Not modified Then Err.Raise 5, , "IFeature.ModifyDefinition returned False: " & callInputs
    stepLabel = currentIdentity & ": GetDefinition"
3452     Set afterData = feature.GetDefinition()
3453     typeText = "no definition"
    stepLabel = currentIdentity & ": Type"
3455     If Not afterData Is Nothing Then typeText = CStr(afterData.Type)
3456     probeNote = chosen & ": " & callInputs & "; Type after modify=" & typeText
3457     Set VariableFilletCandidate = feature
End Function

Private Sub AssignFilletRadii(ByVal filletData As Object, ByVal edge As Object, ByVal startRadius As Double, ByVal endRadius As Double)
    ' SetRadius on the two end-vertex fillet items; the item to vertex mapping is checked, never assumed.
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadii(1) As Double, matched As Long, k As Long, index As Long
    Dim assigned(1) As Boolean, failure As String
    stepLabel = currentIdentity & ": GetStartVertex"
3465     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3467     Set ends(1) = edge.GetEndVertex()
3468     endRadii(0) = startRadius: endRadii(1) = endRadius
    stepLabel = currentIdentity & ": FilletItemsCount"
3470     For index = 0 To filletData.FilletItemsCount - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3472         Set filletItem = filletData.GetFilletItemAtIndex(index)
3473         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3474         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3476         point = filletItem.GetPoint()
3477         failure = Err.Description
3478         If Err.Number <> 0 Then point = Empty
3479         Err.Clear
3480         On Error GoTo 0
3481         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3482         matched = -1
3483         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3485             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3487         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3488         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3489         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3491         filletData.SetRadius filletItem, endRadii(matched)
    Next index
3493     callInputs = callInputs & "; radii set start,end=" & NumberList(Array(startRadius, endRadius))
End Sub

Private Function YesNo(ByVal value As Boolean) As String
3497     If value Then
3498         YesNo = "True"
    Else
3500         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3509     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3511     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3513     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3514     If selected Or after = before + 1 Then
3515         If Not selected Then
3516             RecordMitigation "feature-select2-false-but-selected", True, True
3517             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3519         Exit Sub
    End If
3521     If Len(byNameType) > 0 Then
3522         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3524         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3526         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3527             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3528             Exit Sub
        End If
    End If
3531     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3537     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3538     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3540         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3542         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3544         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3545         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3546         If grew = 1 Then
3547             If i > 0 Then
3548                 RecordMitigation "start-point-select-type", True, True
3549                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3551             SelectStartPoint = CStr(kinds(i))
3552             Exit Function
        End If
    Next i
3555     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3561     If candidate Is Nothing Then
3562         Set made = NewestFeature()
    Else
3564         Set made = candidate
    End If
3566     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3568     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3570     shown = made.Name
3571     For Each piece In Split(LCase$(wanted), "|")
3572         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3574     If shown = beforeName Or Not found Then
3575         stepLabel = currentIdentity & ": " & apiName
3576         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3578     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3583     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3585     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3589     If returned Then Exit Sub
3590     RecordMitigation "variable-helix-call-returned-false", False, True
3591     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3599     Set helixData = helix.GetDefinition()
3600     If helixData Is Nothing Then
3601         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3602         Exit Sub
    End If
3604     pitchCount = "n/a"
3605     If wantVariable Then
3606         pitchCount = "unreadable"
3607         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3609         pitchCount = CStr(helixData.PitchCount)
3610         If Err.Number <> 0 Then pitchCount = "unreadable"
3611         Err.Clear
3612         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3615     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3617     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3622     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3623     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3625         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3627     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3629         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3631     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3633         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3635     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3636     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3643     doc.ClearSelection2 True
3644     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3645     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3647     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3648     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3649     HelixReadBack made, expected, label, False
3650     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 10 candidates: HeightAndPitch with each region's
    ' cumulative height (the mean pitch of a region times its revolutions), or PitchAndRevolution with its revolutions; the sketch
    ' selected by Select2 or by name.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long, byHeight As Boolean
    Dim total As Double, argument As Double
3659     chosen = probeCandidate
3660     If Not IsVariableCandidate(chosen) Then chosen = "height-pitch-cumulative-height"
3661     byHeight = (Left$(chosen, 12) = "height-pitch")
3662     If byHeight Then defined = swHelixDefinedBy_HeightAndPitch Else defined = swHelixDefinedBy_PitchAndRevolution
    stepLabel = currentIdentity & ": ClearSelection2"
3664     doc.ClearSelection2 True
3665     If Right$(chosen, 14) = "sketch-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3667         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3669         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch " & sketchFeature.Name & " could not be selected by name" & SelectionSummary()
    Else
3671         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
3673     beforeName = NewestName()
3674     If IsVariableCandidate(probeCandidate) Then probeNote = chosen & ": Helixdef " & CStr(defined) & ", region argument " & IIf(byHeight, "cumulative height", "revolutions")
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3676     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3678     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3679     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3680         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3681         If byHeight Then argument = total Else argument = regions(3 * i)
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3683         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(argument, regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3686     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3687     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3688     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3689     Set BuildVariableHelix = made
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3694     IsVariableCandidate = (itemName = "height-pitch-cumulative-height" Or itemName = "revolution-pitch-revolutions" Or itemName = "height-pitch-sketch-by-name" Or itemName = "revolution-pitch-sketch-by-name")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3703     Set reference = curveFeature.GetSpecificFeature2()
3704     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3706     Set firstEdge = reference.GetFirstSegment()
3707     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3709     Set curveObject = firstEdge.GetCurve()
3710     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3712     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3714     values = curveObject.Evaluate2(startParameter, 1)
3715     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3716     first = LBound(values)
3717     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3718     For i = 0 To 2
3719         helixStart(i) = CDbl(values(first + i))
3720         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3722     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3723     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3724     For i = 0 To 2
3725         helixTangent(i) = helixTangent(i) / length
    Next i
3727     helixStartKnown = True
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3734     doc.SketchManager.Insert3DSketch True
3735     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
3736     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
3738     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
3739     EndEntity
3740     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3742     doc.SketchManager.Insert3DSketch True
3743     Set sketchFeature = NewestFeature()
3744     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3746     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3748     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3750     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
3752     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
3760     CurveStart curveFeature
3761     note = ""
3762     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
3763     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
3765     chosen = probeCandidate
3766     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
3768     doc.ClearSelection2 True
3769     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3770     first = swRefPlaneReferenceConstraint_Perpendicular
3771     second = swRefPlaneReferenceConstraint_Coincident
3772     If chosen = "origin-on-curve" Then
3773         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
3774         second = 0
3775         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
3777         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
3779         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
3781     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
3782     If chosen = probeCandidate Then probeNote = chosen & ": " & how
3783     summary = SelectionSummary()
3784     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3786     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
3787     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3788     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
3793     If helixStartKnown Then
3794         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
3796         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double
3804     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
3806     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
3807     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
3808     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
3809     first = LBound(matrix)
3810     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
3811     If dotValue > 1# Then dotValue = 1#
3812     If dotValue < 0.000000000001 Then
3813         angle = 1.5707963267949
    Else
3815         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
3817     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
3819     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
3820     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3826     doc.ClearSelection2 True
3827     sketchPlane = "on_plane"
3828     Require planeFeature, "Profile plane was not built"
3829     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3831     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3833     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3838     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3839     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3840     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3847     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3849     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3851     Set centrePoint = circleSegment.GetCenterPoint2()
3852     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3854     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3856     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3858     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3860     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3862     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3863     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3865     doc.SketchAddConstraints "sgATPIERCE"
3866     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3867     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3869     doc.ClearSelection2 True
3870     Exit Sub
Skipped:
3872     reason = Err.Description
3873     On Error Resume Next
3874     RecordMitigation "pierce-relation-skipped", True, True
3875     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3876     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3878     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3882     Select Case index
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
3994     Select Case index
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
4106     Select Case index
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
4118     Select Case index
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
4230     checkFailures = ""
4231     checkReport = ""
4232     Select Case index
        Case 0
4234             ExpectVolume 6000.0#
4235             ExpectBound 0, -1, -10.0#
4236             ExpectBound 1, -1, -15.0#
4237             ExpectBound 2, -1, 0.0#
4238             ExpectBound 0, 1, 10.0#
4239             ExpectBound 1, 1, 15.0#
4240             ExpectBound 2, 1, 10.0#
        Case 1
4242             ExpectVolume 7200.0#
4243             ExpectBound 0, -1, -10.0#
4244             ExpectBound 1, -1, -15.0#
4245             ExpectBound 2, -1, 0.0#
4246             ExpectBound 0, 1, 10.0#
4247             ExpectBound 1, 1, 15.0#
4248             ExpectBound 2, 1, 12.0#
        Case 2
4250             ExpectVolume 62831.85#
4251             ExpectBound 0, -1, -30.0#
4252             ExpectBound 1, -1, -30.0#
4253             ExpectBound 2, -1, 0.0#
4254             ExpectBound 0, 1, 30.0#
4255             ExpectBound 1, 1, 30.0#
4256             ExpectBound 2, 1, 40.0#
        Case 3
4258             ExpectVolume 47123.89#
4259             ExpectBound 2, -1, 0.0#
4260             ExpectBound 2, 1, 40.0#
        Case 4
4262             ExpectVolume 5803.65#
4263             ExpectBound 0, -1, -10.0#
4264             ExpectBound 1, -1, -15.0#
4265             ExpectBound 2, -1, 0.0#
4266             ExpectBound 0, 1, 10.0#
4267             ExpectBound 1, 1, 15.0#
4268             ExpectBound 2, 1, 10.0#
        Case 5
4270             ExpectVolume 5671.7#
4271             ExpectBound 0, -1, -10.0#
4272             ExpectBound 1, -1, -15.0#
4273             ExpectBound 2, -1, 0.0#
4274             ExpectBound 0, 1, 10.0#
4275             ExpectBound 1, 1, 15.0#
4276             ExpectBound 2, 1, 10.0#
        Case 6
4278             ExpectVolume 5991.42#
4279             ExpectBound 0, -1, -10.0#
4280             ExpectBound 1, -1, -15.0#
4281             ExpectBound 2, -1, 0.0#
4282             ExpectBound 0, 1, 10.0#
4283             ExpectBound 1, 1, 15.0#
4284             ExpectBound 2, 1, 10.0#
        Case 7
4286             ExpectVolume 5980.69#
4287             ExpectBound 0, -1, -10.0#
4288             ExpectBound 1, -1, -15.0#
4289             ExpectBound 2, -1, 0.0#
4290             ExpectBound 0, 1, 10.0#
4291             ExpectBound 1, 1, 15.0#
4292             ExpectBound 2, 1, 10.0#
        Case 8
4294             ExpectVolume 5982.83#
4295             ExpectBound 0, -1, -10.0#
4296             ExpectBound 1, -1, -15.0#
4297             ExpectBound 2, -1, 0.0#
4298             ExpectBound 0, 1, 10.0#
4299             ExpectBound 1, 1, 15.0#
4300             ExpectBound 2, 1, 10.0#
        Case 9
4302             ExpectBound 0, -1, -10.0#
4303             ExpectBound 1, -1, -15.0#
4304             ExpectBound 2, -1, 0.0#
4305             ExpectBound 0, 1, 10.0#
4306             ExpectBound 1, 1, 15.0#
4307             ExpectBound 2, 1, 10.0#
        Case 10
4309             ExpectBound 0, -1, -10.0#
4310             ExpectBound 1, -1, -15.0#
4311             ExpectBound 2, -1, 0.0#
4312             ExpectBound 0, 1, 10.0#
4313             ExpectBound 1, 1, 15.0#
4314             ExpectBound 2, 1, 10.0#
        Case 11
4316             ExpectVolume 5990.0#
4317             ExpectBound 0, -1, -10.0#
4318             ExpectBound 1, -1, -15.0#
4319             ExpectBound 2, -1, 0.0#
4320             ExpectBound 0, 1, 10.0#
4321             ExpectBound 1, 1, 15.0#
4322             ExpectBound 2, 1, 10.0#
        Case 12
4324             ExpectVolume 5977.5#
4325             ExpectBound 0, -1, -10.0#
4326             ExpectBound 1, -1, -15.0#
4327             ExpectBound 2, -1, 0.0#
4328             ExpectBound 0, 1, 10.0#
4329             ExpectBound 1, 1, 15.0#
4330             ExpectBound 2, 1, 10.0#
        Case 13
4332             ExpectVolume 5980.0#
4333             ExpectBound 0, -1, -10.0#
4334             ExpectBound 1, -1, -15.0#
4335             ExpectBound 2, -1, 0.0#
4336             ExpectBound 0, 1, 10.0#
4337             ExpectBound 1, 1, 15.0#
4338             ExpectBound 2, 1, 10.0#
        Case 14
4340             ExpectVolume 5980.0#
4341             ExpectBound 0, -1, -10.0#
4342             ExpectBound 1, -1, -15.0#
4343             ExpectBound 2, -1, 0.0#
4344             ExpectBound 0, 1, 10.0#
4345             ExpectBound 1, 1, 15.0#
4346             ExpectBound 2, 1, 10.0#
        Case 15
4348             ExpectVolume 5976.91#
4349             ExpectBound 0, -1, -10.0#
4350             ExpectBound 1, -1, -15.0#
4351             ExpectBound 2, -1, 0.0#
4352             ExpectBound 0, 1, 10.0#
4353             ExpectBound 1, 1, 15.0#
4354             ExpectBound 2, 1, 10.0#
        Case 16
4356             ExpectVolume 5976.91#
4357             ExpectBound 0, -1, -10.0#
4358             ExpectBound 1, -1, -15.0#
4359             ExpectBound 2, -1, 0.0#
4360             ExpectBound 0, 1, 10.0#
4361             ExpectBound 1, 1, 15.0#
4362             ExpectBound 2, 1, 10.0#
        Case 17
4364             ExpectVolume 2098.5#
4365             ExpectBound 0, -1, -10.0#
4366             ExpectBound 1, -1, -15.0#
4367             ExpectBound 2, -1, 0.0#
4368             ExpectBound 0, 1, 10.0#
4369             ExpectBound 1, 1, 15.0#
4370             ExpectBound 2, 1, 10.0#
        Case 18
4372             ExpectVolume 2672.0#
4373             ExpectBound 0, -1, -10.0#
4374             ExpectBound 1, -1, -15.0#
4375             ExpectBound 2, -1, 0.0#
4376             ExpectBound 0, 1, 10.0#
4377             ExpectBound 1, 1, 15.0#
4378             ExpectBound 2, 1, 10.0#
        Case 19
4380             ExpectVolume 11623.01#
4381             ExpectBound 0, -1, 0.0#
4382             ExpectBound 1, -1, 0.0#
4383             ExpectBound 2, -1, 0.0#
4384             ExpectBound 0, 1, 60.0#
4385             ExpectBound 1, 1, 40.0#
4386             ExpectBound 2, 1, 5.0#
        Case 20
4388             ExpectVolume 11497.35#
4389             ExpectBound 0, -1, 0.0#
4390             ExpectBound 1, -1, 0.0#
4391             ExpectBound 2, -1, 0.0#
4392             ExpectBound 0, 1, 60.0#
4393             ExpectBound 1, 1, 40.0#
4394             ExpectBound 2, 1, 5.0#
        Case 21
4396             ExpectVolume 13288.94#
4397             ExpectBound 0, -1, -30.0#
4398             ExpectBound 1, -1, -30.0#
4399             ExpectBound 2, -1, 0.0#
4400             ExpectBound 0, 1, 30.0#
4401             ExpectBound 1, 1, 30.0#
4402             ExpectBound 2, 1, 5.0#
        Case 22
4404             ExpectVolume 13006.19#
4405             ExpectBound 0, -1, -30.0#
4406             ExpectBound 1, -1, -30.0#
4407             ExpectBound 2, -1, 0.0#
4408             ExpectBound 0, 1, 30.0#
4409             ExpectBound 1, 1, 30.0#
4410             ExpectBound 2, 1, 5.0#
        Case 23
4412             ExpectVolume 6250.0#
4413             ExpectBound 0, -1, -10.0#
4414             ExpectBound 1, -1, -20.0#
4415             ExpectBound 2, -1, 0.0#
4416             ExpectBound 0, 1, 10.0#
4417             ExpectBound 1, 1, 20.0#
4418             ExpectBound 2, 1, 10.0#
        Case 24
4420             ExpectVolume 6300.0#
4421             ExpectBound 0, -1, -10.0#
4422             ExpectBound 1, -1, -20.0#
4423             ExpectBound 2, -1, 0.0#
4424             ExpectBound 0, 1, 10.0#
4425             ExpectBound 1, 1, 20.0#
4426             ExpectBound 2, 1, 10.0#
        Case 25
4428             ExpectVolume 825.71#
        Case 26
4430             ExpectVolume 1290.17#
        Case 27
4432             ExpectBound 0, -1, -10.0#
4433             ExpectBound 1, -1, -10.0#
4434             ExpectBound 2, -1, 0.0#
4435             ExpectBound 0, 1, 10.0#
4436             ExpectBound 1, 1, 10.0#
4437             ExpectBound 2, 1, 30.0#
        Case 28
4439             ExpectBound 0, -1, -10.0#
4440             ExpectBound 1, -1, -10.0#
4441             ExpectBound 2, -1, 0.0#
4442             ExpectBound 0, 1, 10.0#
4443             ExpectBound 1, 1, 10.0#
4444             ExpectBound 2, 1, 40.0#
        Case 29
4446             ExpectVolume 6000.0#
4447             ExpectSize 0, 20.0#
4448             ExpectSize 1, 30.0#
4449             ExpectSize 2, 10.0#
        Case 30
4451             ExpectVolume 9375.0#
4452             ExpectSize 0, 25.0#
4453             ExpectSize 1, 30.0#
4454             ExpectSize 2, 12.5#
        Case 31
4456             ExpectVolume 392.7#
4457             ExpectBound 0, -1, -5.0#
4458             ExpectBound 1, -1, -5.0#
4459             ExpectBound 2, -1, 15.0#
4460             ExpectBound 0, 1, 5.0#
4461             ExpectBound 1, 1, 5.0#
4462             ExpectBound 2, 1, 20.0#
        Case 32
4464             ExpectVolume 392.7#
4465             ExpectBound 0, -1, -5.0#
4466             ExpectBound 1, -1, -5.0#
4467             ExpectBound 2, -1, 20.0#
4468             ExpectBound 0, 1, 5.0#
4469             ExpectBound 1, 1, 5.0#
4470             ExpectBound 2, 1, 25.0#
        Case 33
4472             ExpectVolume 299.43#
        Case 34
4474             ExpectVolume 318.09#
        Case 35
4476             ExpectVolume 6000.0#
4477             ExpectBound 0, -1, -10.0#
4478             ExpectBound 1, -1, -15.0#
4479             ExpectBound 2, -1, 0.0#
4480             ExpectBound 0, 1, 10.0#
4481             ExpectBound 1, 1, 15.0#
4482             ExpectBound 2, 1, 10.0#
        Case 36
4484             ExpectVolume 6000.0#
4485             ExpectBound 0, -1, -10.0#
4486             ExpectBound 1, -1, -15.0#
4487             ExpectBound 2, -1, 0.0#
4488             ExpectBound 0, 1, 10.0#
4489             ExpectBound 1, 1, 15.0#
4490             ExpectBound 2, 1, 10.0#
        Case 37
4492             ExpectVolume 392.7#
4493             ExpectSize 0, 5.0#
4494             ExpectSize 1, 5.0#
4495             ExpectSize 2, 20.0#
        Case 38
4497             ExpectVolume 12000.0#
4498             ExpectBound 0, -1, 0.0#
4499             ExpectBound 1, -1, 0.0#
4500             ExpectBound 2, -1, 0.0#
4501             ExpectBound 0, 1, 100.0#
4502             ExpectBound 1, 1, 60.0#
4503             ExpectBound 2, 1, 2.0#
4504             ExpectSheet "bend_radius", 1.0#
4505             ExpectSheet "k_factor", 0.44#
4506             ExpectSheet "thickness", 2.0#
        Case 39
4508             ExpectVolume 15000.0#
4509             ExpectBound 0, -1, 0.0#
4510             ExpectBound 1, -1, 0.0#
4511             ExpectBound 2, -1, 0.0#
4512             ExpectBound 0, 1, 100.0#
4513             ExpectBound 1, 1, 60.0#
4514             ExpectBound 2, 1, 2.5#
4515             ExpectSheet "bend_radius", 1.0#
4516             ExpectSheet "k_factor", 0.44#
4517             ExpectSheet "thickness", 2.5#
        Case 40
4519             ExpectVolume 15428.32#
4520             ExpectBound 0, -1, 0.0#
4521             ExpectBound 1, -1, 0.0#
4522             ExpectBound 2, -1, 0.0#
4523             ExpectBound 0, 1, 100.0#
4524             ExpectBound 2, 1, 20.0#
4525             ExpectSheet "bend_radius", 1.0#
4526             ExpectSheet "k_factor", 0.44#
4527             ExpectSheet "thickness", 2.0#
        Case 41
4529             ExpectVolume 16428.32#
4530             ExpectBound 0, -1, 0.0#
4531             ExpectBound 1, -1, 0.0#
4532             ExpectBound 2, -1, 0.0#
4533             ExpectBound 0, 1, 100.0#
4534             ExpectBound 2, 1, 25.0#
4535             ExpectSheet "bend_radius", 1.0#
4536             ExpectSheet "k_factor", 0.44#
4537             ExpectSheet "thickness", 2.0#
        Case 42
4539             ExpectSheet "bend_radius", 1.0#
4540             ExpectSheet "k_factor", 0.44#
4541             ExpectSheet "thickness", 2.0#
        Case 43
4543             ExpectSheet "bend_radius", 1.0#
4544             ExpectSheet "k_factor", 0.44#
4545             ExpectSheet "thickness", 2.0#
        Case 44
4547             ExpectSheet "bend_radius", 1.0#
4548             ExpectSheet "k_factor", 0.44#
4549             ExpectSheet "thickness", 2.0#
        Case 45
4551             ExpectBound 0, -1, 0.0#
4552             ExpectBound 1, -1, 0.0#
4553             ExpectBound 2, -1, 0.0#
4554             ExpectBound 0, 1, 100.0#
4555             ExpectBound 2, 1, 20.0#
4556             ExpectSheet "bend_radius", 1.0#
4557             ExpectSheet "k_factor", 0.44#
4558             ExpectSheet "thickness", 2.0#
        Case 46
4560             ExpectBound 0, -1, 0.0#
4561             ExpectBound 1, -1, 0.0#
4562             ExpectBound 2, -1, 0.0#
4563             ExpectBound 0, 1, 100.0#
4564             ExpectBound 2, 1, 20.0#
4565             ExpectSheet "bend_radius", 1.0#
4566             ExpectSheet "k_factor", 0.44#
4567             ExpectSheet "thickness", 2.0#
        Case 47
4569             ExpectVolume 15428.32#
4570             ExpectBound 0, -1, 0.0#
4571             ExpectBound 1, -1, 0.0#
4572             ExpectBound 2, -1, 0.0#
4573             ExpectBound 0, 1, 100.0#
4574             ExpectBound 2, 1, 20.0#
4575             ExpectSheet "bend_radius", 1.0#
4576             ExpectSheet "k_factor", 0.44#
4577             ExpectSheet "thickness", 2.0#
        Case 49
4579             ExpectBound 0, -1, 0.0#
4580             ExpectBound 1, -1, 0.0#
4581             ExpectBound 2, -1, 0.0#
4582             ExpectBound 2, 1, 20.0#
4583             ExpectSheet "bend_radius", 1.0#
4584             ExpectSheet "k_factor", 0.44#
4585             ExpectSheet "thickness", 2.0#
        Case 50
4587             ExpectBound 0, -1, 0.0#
4588             ExpectBound 1, -1, 0.0#
4589             ExpectBound 2, -1, 0.0#
4590             ExpectBound 2, 1, 20.0#
4591             ExpectSheet "bend_radius", 1.0#
4592             ExpectSheet "k_factor", 0.44#
4593             ExpectSheet "thickness", 2.0#
        Case 51
4595             ExpectBound 0, -1, 0.0#
4596             ExpectBound 1, -1, 0.0#
4597             ExpectBound 2, -1, 0.0#
4598             ExpectBound 2, 1, 20.0#
4599             ExpectSheet "bend_radius", 1.0#
4600             ExpectSheet "k_factor", 0.44#
4601             ExpectSheet "thickness", 2.0#
        Case 52
4603             ExpectBound 0, -1, 0.0#
4604             ExpectBound 1, -1, 0.0#
4605             ExpectBound 2, -1, 0.0#
4606             ExpectBound 2, 1, 20.0#
4607             ExpectSheet "bend_radius", 1.0#
4608             ExpectSheet "k_factor", 0.44#
4609             ExpectSheet "thickness", 2.0#
        Case 53
4611             ExpectBound 0, -1, 0.0#
4612             ExpectBound 1, -1, 0.0#
4613             ExpectBound 2, -1, 0.0#
4614             ExpectBound 2, 1, 20.0#
4615             ExpectSheet "bend_radius", 1.0#
4616             ExpectSheet "k_factor", 0.44#
4617             ExpectSheet "thickness", 2.0#
        Case 54
4619             ExpectBound 0, -1, 0.0#
4620             ExpectBound 1, -1, 0.0#
4621             ExpectBound 2, -1, 0.0#
4622             ExpectBound 2, 1, 20.0#
4623             ExpectSheet "bend_radius", 1.0#
4624             ExpectSheet "k_factor", 0.44#
4625             ExpectSheet "thickness", 2.0#
        Case 55
4627             ExpectVolume 16970.8#
4628             ExpectSheet "bend_radius", 1.0#
4629             ExpectSheet "k_factor", 0.44#
4630             ExpectSheet "thickness", 2.0#
        Case 56
4632             ExpectVolume 17027.88#
4633             ExpectSheet "bend_radius", 1.0#
4634             ExpectSheet "k_factor", 0.44#
4635             ExpectSheet "thickness", 2.0#
        Case 60
4637             ExpectVolume 16970.8#
4638             ExpectSheet "bend_radius", 1.0#
4639             ExpectSheet "k_factor", 0.44#
4640             ExpectSheet "thickness", 2.0#
        Case 61
4642             ExpectSheet "bend_radius", 1.0#
4643             ExpectSheet "k_factor", 0.44#
4644             ExpectSheet "thickness", 2.0#
        Case 62
4646             ExpectBound 0, -1, 0.0#
4647             ExpectBound 1, -1, 0.0#
4648             ExpectBound 2, -1, 0.0#
4649             ExpectBound 2, 1, 20.0#
4650             ExpectSheet "bend_radius", 1.0#
4651             ExpectSheet "k_factor", 0.44#
4652             ExpectSheet "thickness", 2.0#
        Case 63
4654             ExpectVolume 15428.32#
4655             ExpectSheet "bend_radius", 1.0#
4656             ExpectSheet "k_factor", 0.44#
4657             ExpectSheet "thickness", 2.0#
        Case 64
4659             ExpectVolume 15428.32#
4660             ExpectSheet "bend_radius", 1.0#
4661             ExpectSheet "k_factor", 0.44#
4662             ExpectSheet "thickness", 2.0#
        Case 65
4664             ExpectVolume 15428.32#
4665             ExpectSheet "bend_radius", 1.0#
4666             ExpectSheet "k_factor", 0.44#
4667             ExpectSheet "thickness", 2.0#
        Case 66
4669             ExpectVolume 15428.32#
4670             ExpectSheet "bend_radius", 1.0#
4671             ExpectSheet "k_factor", 0.44#
4672             ExpectSheet "thickness", 2.0#
        Case 67
4674             ExpectVolume 11996.14#
4675             ExpectBound 0, -1, 0.0#
4676             ExpectBound 1, -1, 0.0#
4677             ExpectBound 2, -1, 0.0#
4678             ExpectBound 0, 1, 100.0#
4679             ExpectBound 1, 1, 60.0#
4680             ExpectBound 2, 1, 2.0#
4681             ExpectSheet "bend_radius", 1.0#
4682             ExpectSheet "k_factor", 0.44#
4683             ExpectSheet "thickness", 2.0#
        Case 68
4685             ExpectVolume 11989.27#
4686             ExpectBound 0, -1, 0.0#
4687             ExpectBound 1, -1, 0.0#
4688             ExpectBound 2, -1, 0.0#
4689             ExpectBound 0, 1, 100.0#
4690             ExpectBound 1, 1, 60.0#
4691             ExpectBound 2, 1, 2.0#
4692             ExpectSheet "bend_radius", 1.0#
4693             ExpectSheet "k_factor", 0.44#
4694             ExpectSheet "thickness", 2.0#
        Case 69
4696             ExpectVolume 11984.55#
4697             ExpectBound 0, -1, 0.0#
4698             ExpectBound 1, -1, 0.0#
4699             ExpectBound 2, -1, 0.0#
4700             ExpectBound 0, 1, 100.0#
4701             ExpectBound 1, 1, 60.0#
4702             ExpectBound 2, 1, 2.0#
4703             ExpectSheet "bend_radius", 1.0#
4704             ExpectSheet "k_factor", 0.44#
4705             ExpectSheet "thickness", 2.0#
        Case 70
4707             ExpectVolume 11943.45#
4708             ExpectBound 0, -1, 0.0#
4709             ExpectBound 1, -1, 0.0#
4710             ExpectBound 2, -1, 0.0#
4711             ExpectBound 0, 1, 100.0#
4712             ExpectBound 1, 1, 60.0#
4713             ExpectBound 2, 1, 2.0#
4714             ExpectSheet "bend_radius", 1.0#
4715             ExpectSheet "k_factor", 0.44#
4716             ExpectSheet "thickness", 2.0#
        Case 71
4718             ExpectVolume 11830.35#
4719             ExpectBound 0, -1, 0.0#
4720             ExpectBound 1, -1, 0.0#
4721             ExpectBound 2, -1, 0.0#
4722             ExpectBound 0, 1, 100.0#
4723             ExpectBound 1, 1, 60.0#
4724             ExpectBound 2, 1, 2.0#
4725             ExpectSheet "bend_radius", 1.0#
4726             ExpectSheet "k_factor", 0.44#
4727             ExpectSheet "thickness", 2.0#
        Case 72
4729             ExpectVolume 11660.71#
4730             ExpectBound 0, -1, 0.0#
4731             ExpectBound 1, -1, 0.0#
4732             ExpectBound 2, -1, 0.0#
4733             ExpectBound 0, 1, 100.0#
4734             ExpectBound 1, 1, 60.0#
4735             ExpectBound 2, 1, 2.0#
4736             ExpectSheet "bend_radius", 1.0#
4737             ExpectSheet "k_factor", 0.44#
4738             ExpectSheet "thickness", 2.0#
        Case 73
4740             ExpectVolume 11660.71#
4741             ExpectBound 0, -1, 0.0#
4742             ExpectBound 1, -1, 0.0#
4743             ExpectBound 2, -1, 0.0#
4744             ExpectBound 0, 1, 100.0#
4745             ExpectBound 1, 1, 60.0#
4746             ExpectBound 2, 1, 2.0#
4747             ExpectSheet "bend_radius", 1.0#
4748             ExpectSheet "k_factor", 0.44#
4749             ExpectSheet "thickness", 2.0#
        Case 97
4751             ExpectVolume 792.06#
4752             ExpectBound 0, -1, -11.0#
4753             ExpectBound 1, -1, -0.997#
4754             ExpectBound 2, -1, -11.0#
4755             ExpectBound 0, 1, 11.0#
4756             ExpectBound 1, 1, 20.997#
4757             ExpectBound 2, 1, 11.0#
        Case 98
4759             ExpectVolume 792.06#
4760             ExpectBound 0, -1, -11.0#
4761             ExpectBound 1, -1, -20.997#
4762             ExpectBound 2, -1, -11.0#
4763             ExpectBound 0, 1, 11.0#
4764             ExpectBound 1, 1, 0.997#
4765             ExpectBound 2, 1, 11.0#
        Case 99
4767             ExpectVolume 792.06#
4768             ExpectBound 0, -1, -11.0#
4769             ExpectBound 1, -1, -0.997#
4770             ExpectBound 2, -1, -11.0#
4771             ExpectBound 0, 1, 11.0#
4772             ExpectBound 1, 1, 20.997#
4773             ExpectBound 2, 1, 11.0#
        Case 100
4775             ExpectVolume 792.06#
4776             ExpectBound 0, -1, -11.0#
4777             ExpectBound 1, -1, -0.997#
4778             ExpectBound 2, -1, -11.0#
4779             ExpectBound 0, 1, 11.0#
4780             ExpectBound 1, 1, 20.997#
4781             ExpectBound 2, 1, 11.0#
        Case 101
4783             ExpectVolume 792.06#
4784             ExpectBound 0, -1, -11.0#
4785             ExpectBound 1, -1, -0.997#
4786             ExpectBound 2, -1, -11.0#
4787             ExpectBound 0, 1, 11.0#
4788             ExpectBound 1, 1, 20.997#
4789             ExpectBound 2, 1, 11.0#
        Case 102
4791             ExpectVolume 1580.51#
4792             ExpectBound 1, -1, -1.0#
4793             ExpectBound 1, 1, 1.0#
4794             ExpectSize 0, 59.512#
4795             ExpectSize 1, 2.0#
4796             ExpectSize 2, 57.023#
        Case 103
4798             ExpectBound 1, -1, -0.997#
4799             ExpectBound 1, 1, 20.998#
4800             ExpectSize 0, 28.612#
4801             ExpectSize 1, 21.995#
4802             ExpectSize 2, 28.173#
        Case 104
4804             ExpectBound 0, -1, -11.0#
4805             ExpectBound 1, -1, -0.997#
4806             ExpectBound 2, -1, -11.0#
4807             ExpectBound 0, 1, 11.0#
4808             ExpectBound 2, 1, 11.0#
        Case 105
4810             ExpectVolume 9608.63#
4811             ExpectBound 0, -1, 0.0#
4812             ExpectBound 1, -1, 0.0#
4813             ExpectBound 2, -1, 0.0#
4814             ExpectBound 0, 1, 40.0#
4815             ExpectBound 1, 1, 30.0#
4816             ExpectBound 2, 1, 30.0#
    End Select
4818     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
4822     Select Case index
        Case 9: CandidateCount = 6
        Case 10: CandidateCount = 6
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
        Case 97: CandidateCount = 3
        Case 98: CandidateCount = 3
        Case 99: CandidateCount = 3
        Case 100: CandidateCount = 3
        Case 101: CandidateCount = 3
        Case 102: CandidateCount = 3
        Case 103: CandidateCount = 3
        Case 104: CandidateCount = 4
    End Select
End Function

Private Function CandidateName(ByVal index As Long, ByVal number As Long) As String
4849     Select Case index
        Case 9
4851             If number = 1 Then CandidateName = "legacy-routes"
4852             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
4853             If number = 3 Then CandidateName = "featurefillet-newer-api"
4854             If number = 4 Then CandidateName = "constant-then-modify"
4855             If number = 5 Then CandidateName = "constant-then-modify-access"
4856             If number = 6 Then CandidateName = "featuredata-no-access"
        Case 10
4858             If number = 1 Then CandidateName = "legacy-routes"
4859             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
4860             If number = 3 Then CandidateName = "featurefillet-newer-api"
4861             If number = 4 Then CandidateName = "constant-then-modify"
4862             If number = 5 Then CandidateName = "constant-then-modify-access"
4863             If number = 6 Then CandidateName = "featuredata-no-access"
        Case 49
4865             If number = 1 Then CandidateName = "length-less-thickness"
4866             If number = 2 Then CandidateName = "profile-less-thickness"
4867             If number = 3 Then CandidateName = "offset-less-thickness"
4868             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
4870             If number = 1 Then CandidateName = "length-less-thickness"
4871             If number = 2 Then CandidateName = "profile-less-thickness"
4872             If number = 3 Then CandidateName = "offset-less-thickness"
4873             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
4875             If number = 1 Then CandidateName = "length-less-thickness"
4876             If number = 2 Then CandidateName = "profile-less-thickness"
4877             If number = 3 Then CandidateName = "offset-less-thickness"
4878             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
4880             If number = 1 Then CandidateName = "length-less-thickness"
4881             If number = 2 Then CandidateName = "profile-less-thickness"
4882             If number = 3 Then CandidateName = "offset-less-thickness"
4883             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
4885             If number = 1 Then CandidateName = "length-less-thickness"
4886             If number = 2 Then CandidateName = "profile-less-thickness"
4887             If number = 3 Then CandidateName = "offset-less-thickness"
4888             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
4890             If number = 1 Then CandidateName = "length-less-thickness"
4891             If number = 2 Then CandidateName = "profile-less-thickness"
4892             If number = 3 Then CandidateName = "offset-less-thickness"
4893             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
4895             If number = 1 Then CandidateName = "reverse-false"
4896             If number = 2 Then CandidateName = "reverse-true"
4897             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4898             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
4900             If number = 1 Then CandidateName = "reverse-false"
4901             If number = 2 Then CandidateName = "reverse-true"
4902             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4903             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
4905             If number = 1 Then CandidateName = "reverse-false"
4906             If number = 2 Then CandidateName = "reverse-true"
4907             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4908             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
4910             If number = 1 Then CandidateName = "reverse-false"
4911             If number = 2 Then CandidateName = "reverse-true"
4912             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4913             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
4915             If number = 1 Then CandidateName = "length-less-thickness"
4916             If number = 2 Then CandidateName = "profile-less-thickness"
4917             If number = 3 Then CandidateName = "offset-less-thickness"
4918             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
4920             If number = 1 Then CandidateName = "edge-distance-align1"
4921             If number = 2 Then CandidateName = "edge-distance-align2"
4922             If number = 3 Then CandidateName = "face-distance-align1"
4923             If number = 4 Then CandidateName = "face-distance-align2"
4924             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
4926             If number = 1 Then CandidateName = "curve-start-vertex"
4927             If number = 2 Then CandidateName = "origin-on-curve"
4928             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 98
4930             If number = 1 Then CandidateName = "curve-start-vertex"
4931             If number = 2 Then CandidateName = "origin-on-curve"
4932             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 99
4934             If number = 1 Then CandidateName = "curve-start-vertex"
4935             If number = 2 Then CandidateName = "origin-on-curve"
4936             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 100
4938             If number = 1 Then CandidateName = "curve-start-vertex"
4939             If number = 2 Then CandidateName = "origin-on-curve"
4940             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 101
4942             If number = 1 Then CandidateName = "curve-start-vertex"
4943             If number = 2 Then CandidateName = "origin-on-curve"
4944             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 102
4946             If number = 1 Then CandidateName = "curve-start-vertex"
4947             If number = 2 Then CandidateName = "origin-on-curve"
4948             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 103
4950             If number = 1 Then CandidateName = "curve-start-vertex"
4951             If number = 2 Then CandidateName = "origin-on-curve"
4952             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 104
4954             If number = 1 Then CandidateName = "height-pitch-cumulative-height"
4955             If number = 2 Then CandidateName = "revolution-pitch-revolutions"
4956             If number = 3 Then CandidateName = "height-pitch-sketch-by-name"
4957             If number = 4 Then CandidateName = "revolution-pitch-sketch-by-name"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
4962     Select Case index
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
5074     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5078     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5084     Select Case index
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
5160             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5161             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5163             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5164             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5166             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5167             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5169             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5170             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5172             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5173             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5175             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5176             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5178             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5179             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5181             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5182             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5184             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5185             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5187             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5188             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5190             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5191             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5193             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5194             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5196             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5197             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5199             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5200             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5202             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5203             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5205             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5206             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5208             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5209             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5211             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5212             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5214             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5215             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5217             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5218             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5220             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5221             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5223             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5224             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5226             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5227             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5238             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5243     Select Case index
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
5276     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5277     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5279     doc.ClearSelection2 True
5280     StartSketch "XY", Nothing, 0.0#
5281     p = LocalPoint(0.0#, 0.0#, 0.0#)
5282     q = p
5283     p(0) = p(0) - 0.01#
5284     p(1) = p(1) - 0.015#
5285     q(0) = q(0) + 0.01#
5286     q(1) = q(1) + 0.015#
5287     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5288     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5290     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5291     EndEntity
5292     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5293     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5294     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5296     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5298     doc.SketchManager.InsertSketch True
5299     Set feature = NewestFeature()
5300     Remember "0", feature
5301     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5302     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5304     doc.ClearSelection2 True
5305     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5307     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5309     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5310     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5318     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5319     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5321     doc.ClearSelection2 True
5322     StartSketch "XY", Nothing, 0.0#
5323     p = LocalPoint(0.0#, 0.0#, 0.0#)
5324     q = p
5325     p(0) = p(0) - 0.01#
5326     p(1) = p(1) - 0.015#
5327     q(0) = q(0) + 0.01#
5328     q(1) = q(1) + 0.015#
5329     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5330     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5332     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5333     EndEntity
5334     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5335     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5336     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5338     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5340     doc.SketchManager.InsertSketch True
5341     Set feature = NewestFeature()
5342     Remember "0", feature
5343     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5344     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5346     doc.ClearSelection2 True
5347     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5349     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5351     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5352     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5361     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5362     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5364     doc.ClearSelection2 True
5365     StartSketch "XZ", Nothing, 0.0#
5366     p = LocalPoint(0.02#, 0.0#, 0.0#)
5367     q = LocalPoint(0.03#, 0.0#, 0.04#)
5368     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5369     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5371     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5372     EndEntity
5373     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5374     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5375     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5377     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5379     doc.SketchManager.InsertSketch True
5380     Set feature = NewestFeature()
5381     Remember "0", feature
5382     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5385     doc.ClearSelection2 True
5386     Set feature = Ref("last")
5387     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5389     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5391     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5393     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5395     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5396     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5405     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5406     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5408     doc.ClearSelection2 True
5409     StartSketch "XZ", Nothing, 0.0#
5410     p = LocalPoint(0.02#, 0.0#, 0.0#)
5411     q = LocalPoint(0.03#, 0.0#, 0.04#)
5412     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5413     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5415     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5416     EndEntity
5417     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5418     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5419     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5421     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5423     doc.SketchManager.InsertSketch True
5424     Set feature = NewestFeature()
5425     Remember "0", feature
5426     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5429     doc.ClearSelection2 True
5430     Set feature = Ref("last")
5431     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5433     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5435     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5437     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5439     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5440     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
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
5484     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5487     doc.ClearSelection2 True
5488     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5489     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5491     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5492     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5501     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5504     doc.ClearSelection2 True
5505     StartSketch "XY", Nothing, 0.0#
5506     p = LocalPoint(0.0#, 0.0#, 0.0#)
5507     q = p
5508     p(0) = p(0) - 0.01#
5509     p(1) = p(1) - 0.015#
5510     q(0) = q(0) + 0.01#
5511     q(1) = q(1) + 0.015#
5512     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5513     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5515     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5516     EndEntity
5517     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5518     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5519     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5521     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5523     doc.SketchManager.InsertSketch True
5524     Set feature = NewestFeature()
5525     Remember "0", feature
5526     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5529     doc.ClearSelection2 True
5530     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5532     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5534     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5535     Remember "1", feature
5536     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5539     doc.ClearSelection2 True
5540     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5541     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5543     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5544     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5552     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5555     doc.ClearSelection2 True
5556     StartSketch "XY", Nothing, 0.0#
5557     p = LocalPoint(0.0#, 0.0#, 0.0#)
5558     q = p
5559     p(0) = p(0) - 0.01#
5560     p(1) = p(1) - 0.015#
5561     q(0) = q(0) + 0.01#
5562     q(1) = q(1) + 0.015#
5563     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5564     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5566     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5567     EndEntity
5568     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5569     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5570     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5572     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5574     doc.SketchManager.InsertSketch True
5575     Set feature = NewestFeature()
5576     Remember "0", feature
5577     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5580     doc.ClearSelection2 True
5581     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5583     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5585     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5586     Remember "1", feature
5587     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5590     doc.ClearSelection2 True
5591     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5593     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5594     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5595     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5603     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5606     doc.ClearSelection2 True
5607     StartSketch "XY", Nothing, 0.0#
5608     p = LocalPoint(0.0#, 0.0#, 0.0#)
5609     q = p
5610     p(0) = p(0) - 0.01#
5611     p(1) = p(1) - 0.015#
5612     q(0) = q(0) + 0.01#
5613     q(1) = q(1) + 0.015#
5614     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5615     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5617     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5618     EndEntity
5619     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5620     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5621     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5623     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5625     doc.SketchManager.InsertSketch True
5626     Set feature = NewestFeature()
5627     Remember "0", feature
5628     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5629     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5631     doc.ClearSelection2 True
5632     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5634     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5636     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5637     Remember "1", feature
5638     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5641     doc.ClearSelection2 True
5642     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5644     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5645     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5646     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5654     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5657     doc.ClearSelection2 True
5658     StartSketch "XY", Nothing, 0.0#
5659     p = LocalPoint(0.0#, 0.0#, 0.0#)
5660     q = p
5661     p(0) = p(0) - 0.01#
5662     p(1) = p(1) - 0.015#
5663     q(0) = q(0) + 0.01#
5664     q(1) = q(1) + 0.015#
5665     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5666     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5668     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5669     EndEntity
5670     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5671     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5672     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5674     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5676     doc.SketchManager.InsertSketch True
5677     Set feature = NewestFeature()
5678     Remember "0", feature
5679     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5682     doc.ClearSelection2 True
5683     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5685     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5687     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5688     Remember "1", feature
5689     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5692     doc.ClearSelection2 True
5693     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5694     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5696     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5697     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5698     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5708     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5711     doc.ClearSelection2 True
5712     StartSketch "XY", Nothing, 0.0#
5713     p = LocalPoint(0.0#, 0.0#, 0.0#)
5714     q = p
5715     p(0) = p(0) - 0.01#
5716     p(1) = p(1) - 0.015#
5717     q(0) = q(0) + 0.01#
5718     q(1) = q(1) + 0.015#
5719     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5720     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5722     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5723     EndEntity
5724     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5725     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5726     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5728     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5730     doc.SketchManager.InsertSketch True
5731     Set feature = NewestFeature()
5732     Remember "0", feature
5733     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5734     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5736     doc.ClearSelection2 True
5737     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5739     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5741     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5742     Remember "1", feature
5743     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5744     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5746     doc.ClearSelection2 True
5747     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5748     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5749     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
5750         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5751         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5753         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5754         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5755         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
5757         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
5759     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5760     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5770     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5773     doc.ClearSelection2 True
5774     StartSketch "XY", Nothing, 0.0#
5775     p = LocalPoint(0.0#, 0.0#, 0.0#)
5776     q = p
5777     p(0) = p(0) - 0.01#
5778     p(1) = p(1) - 0.015#
5779     q(0) = q(0) + 0.01#
5780     q(1) = q(1) + 0.015#
5781     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5782     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5784     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5785     EndEntity
5786     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5787     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5788     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5790     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5792     doc.SketchManager.InsertSketch True
5793     Set feature = NewestFeature()
5794     Remember "0", feature
5795     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5798     doc.ClearSelection2 True
5799     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5801     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5803     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5804     Remember "1", feature
5805     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5808     doc.ClearSelection2 True
5809     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5810     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5811     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
5812         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5813         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5815         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5816         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5817         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
5819         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
5821     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5822     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5830     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5833     doc.ClearSelection2 True
5834     StartSketch "XY", Nothing, 0.0#
5835     p = LocalPoint(0.0#, 0.0#, 0.0#)
5836     q = p
5837     p(0) = p(0) - 0.01#
5838     p(1) = p(1) - 0.015#
5839     q(0) = q(0) + 0.01#
5840     q(1) = q(1) + 0.015#
5841     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5842     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5844     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5845     EndEntity
5846     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5847     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5848     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5850     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5852     doc.SketchManager.InsertSketch True
5853     Set feature = NewestFeature()
5854     Remember "0", feature
5855     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5858     doc.ClearSelection2 True
5859     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5861     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5863     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5864     Remember "1", feature
5865     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5868     doc.ClearSelection2 True
5869     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5871     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5872     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5873     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5881     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5882     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5884     doc.ClearSelection2 True
5885     StartSketch "XY", Nothing, 0.0#
5886     p = LocalPoint(0.0#, 0.0#, 0.0#)
5887     q = p
5888     p(0) = p(0) - 0.01#
5889     p(1) = p(1) - 0.015#
5890     q(0) = q(0) + 0.01#
5891     q(1) = q(1) + 0.015#
5892     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5893     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5895     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5896     EndEntity
5897     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5898     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5899     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5901     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5903     doc.SketchManager.InsertSketch True
5904     Set feature = NewestFeature()
5905     Remember "0", feature
5906     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5907     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5909     doc.ClearSelection2 True
5910     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5912     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5914     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5915     Remember "1", feature
5916     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5919     doc.ClearSelection2 True
5920     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5922     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5923     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5924     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5932     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5933     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5935     doc.ClearSelection2 True
5936     StartSketch "XY", Nothing, 0.0#
5937     p = LocalPoint(0.0#, 0.0#, 0.0#)
5938     q = p
5939     p(0) = p(0) - 0.01#
5940     p(1) = p(1) - 0.015#
5941     q(0) = q(0) + 0.01#
5942     q(1) = q(1) + 0.015#
5943     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5944     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5946     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5947     EndEntity
5948     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5949     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5950     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5952     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5954     doc.SketchManager.InsertSketch True
5955     Set feature = NewestFeature()
5956     Remember "0", feature
5957     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5960     doc.ClearSelection2 True
5961     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5963     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5965     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5966     Remember "1", feature
5967     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5970     doc.ClearSelection2 True
5971     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5972     If swMajor >= 34 Then
5973         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5975         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5978         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5980     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5981     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5989     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5992     doc.ClearSelection2 True
5993     StartSketch "XY", Nothing, 0.0#
5994     p = LocalPoint(0.0#, 0.0#, 0.0#)
5995     q = p
5996     p(0) = p(0) - 0.01#
5997     p(1) = p(1) - 0.015#
5998     q(0) = q(0) + 0.01#
5999     q(1) = q(1) + 0.015#
6000     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6001     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6003     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6004     EndEntity
6005     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6006     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6007     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6009     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6011     doc.SketchManager.InsertSketch True
6012     Set feature = NewestFeature()
6013     Remember "0", feature
6014     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6017     doc.ClearSelection2 True
6018     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6020     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6022     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6023     Remember "1", feature
6024     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6027     doc.ClearSelection2 True
6028     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6029     If swMajor >= 34 Then
6030         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6032         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6035         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6037     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6038     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6046     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6049     doc.ClearSelection2 True
6050     StartSketch "XY", Nothing, 0.0#
6051     p = LocalPoint(0.0#, 0.0#, 0.0#)
6052     q = p
6053     p(0) = p(0) - 0.01#
6054     p(1) = p(1) - 0.015#
6055     q(0) = q(0) + 0.01#
6056     q(1) = q(1) + 0.015#
6057     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6058     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6060     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6061     EndEntity
6062     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6063     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6064     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6066     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6068     doc.SketchManager.InsertSketch True
6069     Set feature = NewestFeature()
6070     Remember "0", feature
6071     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6074     doc.ClearSelection2 True
6075     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6077     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6079     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6080     Remember "1", feature
6081     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6082     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6084     doc.ClearSelection2 True
6085     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6086     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6087     Remember "2", feature
End Sub

Private Sub Build16()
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
6130     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6133     doc.ClearSelection2 True
6134     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6135     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6136     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6144     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6147     doc.ClearSelection2 True
6148     StartSketch "XY", Nothing, 0.0#
6149     p = LocalPoint(0.0#, 0.0#, 0.0#)
6150     q = p
6151     p(0) = p(0) - 0.01#
6152     p(1) = p(1) - 0.015#
6153     q(0) = q(0) + 0.01#
6154     q(1) = q(1) + 0.015#
6155     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6156     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6158     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6159     EndEntity
6160     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6161     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6162     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6164     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6166     doc.SketchManager.InsertSketch True
6167     Set feature = NewestFeature()
6168     Remember "0", feature
6169     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6172     doc.ClearSelection2 True
6173     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6175     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6177     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6178     Remember "1", feature
6179     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6182     doc.ClearSelection2 True
6183     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6185     doc.InsertFeatureShell 0.0015#, False
6186     Set feature = NewestFeature()
6187     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6189     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6190     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6198     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6201     doc.ClearSelection2 True
6202     StartSketch "XY", Nothing, 0.0#
6203     p = LocalPoint(0.0#, 0.0#, 0.0#)
6204     q = p
6205     p(0) = p(0) - 0.01#
6206     p(1) = p(1) - 0.015#
6207     q(0) = q(0) + 0.01#
6208     q(1) = q(1) + 0.015#
6209     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6210     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6212     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6213     EndEntity
6214     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6215     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6216     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6218     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6220     doc.SketchManager.InsertSketch True
6221     Set feature = NewestFeature()
6222     Remember "0", feature
6223     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6226     doc.ClearSelection2 True
6227     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6229     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6231     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6232     Remember "1", feature
6233     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6236     doc.ClearSelection2 True
6237     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6239     doc.InsertFeatureShell 0.002#, False
6240     Set feature = NewestFeature()
6241     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6243     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6244     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6255     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6258     doc.ClearSelection2 True
6259     StartSketch "XY", Nothing, 0.0#
6260     p = LocalPoint(0.0#, 0.0#, 0.0#)
6261     q = LocalPoint(0.06#, 0.04#, 0.0#)
6262     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6263     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6265     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6266     EndEntity
6267     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6268     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6269     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6271     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6273     doc.SketchManager.InsertSketch True
6274     Set feature = NewestFeature()
6275     Remember "0", feature
6276     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6277     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6279     doc.ClearSelection2 True
6280     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6282     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6284     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6285     Remember "1", feature
6286     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6289     doc.ClearSelection2 True
6290     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6291     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6293     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6294     Remember "hole", feature
6295     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6298     doc.ClearSelection2 True
6299     Set axis1 = WorldAxis(1, 0, 0)
6300     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6302     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6304     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6306     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6307     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6309     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6311     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6312     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6323     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6326     doc.ClearSelection2 True
6327     StartSketch "XY", Nothing, 0.0#
6328     p = LocalPoint(0.0#, 0.0#, 0.0#)
6329     q = LocalPoint(0.06#, 0.04#, 0.0#)
6330     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6331     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6333     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6334     EndEntity
6335     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6336     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6337     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6339     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6341     doc.SketchManager.InsertSketch True
6342     Set feature = NewestFeature()
6343     Remember "0", feature
6344     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6347     doc.ClearSelection2 True
6348     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6350     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6352     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6353     Remember "1", feature
6354     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6357     doc.ClearSelection2 True
6358     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6359     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6361     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6362     Remember "hole", feature
6363     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6366     doc.ClearSelection2 True
6367     Set axis1 = WorldAxis(1, 0, 0)
6368     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6370     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6372     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6374     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6375     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6377     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6379     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6380     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6389     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6392     doc.ClearSelection2 True
6393     StartSketch "XY", Nothing, 0.0#
6394     p = LocalPoint(0.0#, 0.0#, 0.0#)
6395     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6396     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6398     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6399     EndEntity
6400     Require segment, "Sketch entity creation failed"
6401     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6403     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6405     doc.SketchManager.InsertSketch True
6406     Set feature = NewestFeature()
6407     Remember "0", feature
6408     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6411     doc.ClearSelection2 True
6412     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6414     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6416     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6417     Remember "1", feature
6418     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6419     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6421     doc.ClearSelection2 True
6422     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6423     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6425     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6426     Remember "hole", feature
6427     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6428     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6430     doc.ClearSelection2 True
6431     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6433     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6435     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6436     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6438     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6440     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6441     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6450     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6453     doc.ClearSelection2 True
6454     StartSketch "XY", Nothing, 0.0#
6455     p = LocalPoint(0.0#, 0.0#, 0.0#)
6456     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6457     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6459     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6460     EndEntity
6461     Require segment, "Sketch entity creation failed"
6462     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6464     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6466     doc.SketchManager.InsertSketch True
6467     Set feature = NewestFeature()
6468     Remember "0", feature
6469     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6472     doc.ClearSelection2 True
6473     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6475     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6477     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6478     Remember "1", feature
6479     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6482     doc.ClearSelection2 True
6483     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6484     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6486     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6487     Remember "hole", feature
6488     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6491     doc.ClearSelection2 True
6492     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6494     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6496     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6497     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6499     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6501     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6502     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6510     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6513     doc.ClearSelection2 True
6514     StartSketch "XY", Nothing, 0.0#
6515     p = LocalPoint(0.0#, 0.0#, 0.0#)
6516     q = p
6517     p(0) = p(0) - 0.01#
6518     p(1) = p(1) - 0.015#
6519     q(0) = q(0) + 0.01#
6520     q(1) = q(1) + 0.015#
6521     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6522     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6524     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6525     EndEntity
6526     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6527     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6528     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6530     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6532     doc.SketchManager.InsertSketch True
6533     Set feature = NewestFeature()
6534     Remember "0", feature
6535     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6538     doc.ClearSelection2 True
6539     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6541     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6543     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6544     Remember "1", feature
6545     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6548     doc.ClearSelection2 True
6549     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6550     p = LocalPoint(0.0#, 0.015#, 0.005#)
6551     q = p
6552     p(0) = p(0) - 0.0025#
6553     p(1) = p(1) - 0.0025#
6554     q(0) = q(0) + 0.0025#
6555     q(1) = q(1) + 0.0025#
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
6569     Remember "boss_profile", feature
6570     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6573     doc.ClearSelection2 True
6574     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6576     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6578     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6579     Remember "boss", feature
6580     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6583     doc.ClearSelection2 True
6584     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6586     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6588     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6589     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6591     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6593     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6594     Remember "4", feature
End Sub

Private Sub Build24()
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
6637     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6640     doc.ClearSelection2 True
6641     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6642     p = LocalPoint(0.0#, 0.015#, 0.005#)
6643     q = p
6644     p(0) = p(0) - 0.003#
6645     p(1) = p(1) - 0.0025#
6646     q(0) = q(0) + 0.003#
6647     q(1) = q(1) + 0.0025#
6648     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6649     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6651     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6652     EndEntity
6653     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6654     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6655     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6657     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6659     doc.SketchManager.InsertSketch True
6660     Set feature = NewestFeature()
6661     Remember "boss_profile", feature
6662     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6665     doc.ClearSelection2 True
6666     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6668     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6670     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6671     Remember "boss", feature
6672     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6675     doc.ClearSelection2 True
6676     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6678     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6680     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6681     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6683     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6685     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6686     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6695     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6698     doc.ClearSelection2 True
6699     StartSketch "XY", Nothing, 0.0#
6700     p = LocalPoint(0.0#, 0.0#, 0.0#)
6701     q = LocalPoint(0.03#, 0.0#, 0.0#)
6702     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6703     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6705     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6706     EndEntity
6707     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6709     segment.ConstructionGeometry = False
6710     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6711     p = LocalPoint(0.03#, 0.0#, 0.0#)
6712     q = LocalPoint(0.04#, 0.01#, 0.0#)
6713     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6714     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6715     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6717     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6718     EndEntity
6719     Require segment, "Sketch entity creation failed"
6720     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6721     p = LocalPoint(0.04#, 0.01#, 0.0#)
6722     q = LocalPoint(0.04#, 0.03#, 0.0#)
6723     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6724     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6726     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6727     EndEntity
6728     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6730     segment.ConstructionGeometry = False
6731     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6733     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6735     doc.SketchManager.InsertSketch True
6736     Set feature = NewestFeature()
6737     Remember "path", feature
6738     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6741     doc.ClearSelection2 True
6742     StartSketch "YZ", Nothing, 0.0#
6743     p = LocalPoint(0.0#, 0.0#, 0.0#)
6744     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6745     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6747     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6748     EndEntity
6749     Require segment, "Sketch entity creation failed"
6750     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6752     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6754     doc.SketchManager.InsertSketch True
6755     Set feature = NewestFeature()
6756     Remember "profile", feature
6757     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6760     doc.ClearSelection2 True
6761     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6763     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6764     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6766     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6768     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6769     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6778     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6781     doc.ClearSelection2 True
6782     StartSketch "XY", Nothing, 0.0#
6783     p = LocalPoint(0.0#, 0.0#, 0.0#)
6784     q = LocalPoint(0.03#, 0.0#, 0.0#)
6785     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6786     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6788     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6789     EndEntity
6790     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6792     segment.ConstructionGeometry = False
6793     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6794     p = LocalPoint(0.03#, 0.0#, 0.0#)
6795     q = LocalPoint(0.04#, 0.01#, 0.0#)
6796     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6797     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6798     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6800     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6801     EndEntity
6802     Require segment, "Sketch entity creation failed"
6803     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6804     p = LocalPoint(0.04#, 0.01#, 0.0#)
6805     q = LocalPoint(0.04#, 0.03#, 0.0#)
6806     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6807     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6809     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6810     EndEntity
6811     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6813     segment.ConstructionGeometry = False
6814     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6816     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6818     doc.SketchManager.InsertSketch True
6819     Set feature = NewestFeature()
6820     Remember "path", feature
6821     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6824     doc.ClearSelection2 True
6825     StartSketch "YZ", Nothing, 0.0#
6826     p = LocalPoint(0.0#, 0.0#, 0.0#)
6827     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6828     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6830     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6831     EndEntity
6832     Require segment, "Sketch entity creation failed"
6833     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6835     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6837     doc.SketchManager.InsertSketch True
6838     Set feature = NewestFeature()
6839     Remember "profile", feature
6840     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6843     doc.ClearSelection2 True
6844     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6846     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6847     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6849     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6851     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6852     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6861     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6864     doc.ClearSelection2 True
6865     StartSketch "XY", Nothing, 0.0#
6866     p = LocalPoint(0.0#, 0.0#, 0.0#)
6867     q = p
6868     p(0) = p(0) - 0.01#
6869     p(1) = p(1) - 0.01#
6870     q(0) = q(0) + 0.01#
6871     q(1) = q(1) + 0.01#
6872     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6873     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6875     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6876     EndEntity
6877     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6878     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6879     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6881     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6883     doc.SketchManager.InsertSketch True
6884     Set feature = NewestFeature()
6885     Remember "bottom", feature
6886     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6887     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6889     doc.ClearSelection2 True
6890     StartSketch "XY", Nothing, 0.03#
6891     p = LocalPoint(0.0#, 0.0#, 0.03#)
6892     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6893     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6895     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6896     EndEntity
6897     Require segment, "Sketch entity creation failed"
6898     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6900     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6902     doc.SketchManager.InsertSketch True
6903     Set feature = NewestFeature()
6904     Remember "top", feature
6905     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6908     doc.ClearSelection2 True
6909     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6911     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6912     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6914     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6916     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6917     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6926     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6927     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6929     doc.ClearSelection2 True
6930     StartSketch "XY", Nothing, 0.0#
6931     p = LocalPoint(0.0#, 0.0#, 0.0#)
6932     q = p
6933     p(0) = p(0) - 0.01#
6934     p(1) = p(1) - 0.01#
6935     q(0) = q(0) + 0.01#
6936     q(1) = q(1) + 0.01#
6937     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6938     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6940     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6941     EndEntity
6942     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6943     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6944     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6946     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6948     doc.SketchManager.InsertSketch True
6949     Set feature = NewestFeature()
6950     Remember "bottom", feature
6951     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6954     doc.ClearSelection2 True
6955     StartSketch "XY", Nothing, 0.04#
6956     p = LocalPoint(0.0#, 0.0#, 0.04#)
6957     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6958     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6960     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6961     EndEntity
6962     Require segment, "Sketch entity creation failed"
6963     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6965     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6967     doc.SketchManager.InsertSketch True
6968     Set feature = NewestFeature()
6969     Remember "top", feature
6970     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6973     doc.ClearSelection2 True
6974     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6976     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6977     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6979     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6981     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6982     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6991     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6992     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6994     doc.ClearSelection2 True
6995     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6997     Set feature = doc.FirstFeature()
6998     Remember "0", feature
6999     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7000     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7002     doc.ClearSelection2 True
7003     StartSketch "XY", Nothing, 0.0#
7004     p = LocalPoint(0.0#, 0.0#, 0.0#)
7005     q = p
7006     p(0) = p(0) - 0.01#
7007     p(1) = p(1) - 0.015#
7008     q(0) = q(0) + 0.01#
7009     q(1) = q(1) + 0.015#
7010     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7011     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7013     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7014     EndEntity
7015     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7016     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7017     Set widthDimension = lastDimension
7018     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7020     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7022     doc.SketchManager.InsertSketch True
7023     Set feature = NewestFeature()
7024     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7025     Set widthDimension = Nothing
7026     Remember "1", feature
7027     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7030     doc.ClearSelection2 True
7031     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7033     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7035     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7036     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7038     Set display = feature.GetFirstDisplayDimension()
7039     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7041     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7042     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7051     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7054     doc.ClearSelection2 True
7055     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7057     Set feature = doc.FirstFeature()
7058     Remember "0", feature
7059     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7062     doc.ClearSelection2 True
7063     StartSketch "XY", Nothing, 0.0#
7064     p = LocalPoint(0.0#, 0.0#, 0.0#)
7065     q = p
7066     p(0) = p(0) - 0.0125#
7067     p(1) = p(1) - 0.015#
7068     q(0) = q(0) + 0.0125#
7069     q(1) = q(1) + 0.015#
7070     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7071     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7073     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7074     EndEntity
7075     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7076     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7077     Set widthDimension = lastDimension
7078     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7080     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7082     doc.SketchManager.InsertSketch True
7083     Set feature = NewestFeature()
7084     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7085     Set widthDimension = Nothing
7086     Remember "1", feature
7087     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7090     doc.ClearSelection2 True
7091     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7093     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7095     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7096     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7098     Set display = feature.GetFirstDisplayDimension()
7099     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7101     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7102     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7109     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7112     doc.ClearSelection2 True
7113     StartSketch "XY", Nothing, 0.015#
7114     p = LocalPoint(0.0#, 0.0#, 0.015#)
7115     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7116     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7118     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7119     EndEntity
7120     Require segment, "Sketch entity creation failed"
7121     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7123     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7125     doc.SketchManager.InsertSketch True
7126     Set feature = NewestFeature()
7127     Remember "0", feature
7128     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7131     doc.ClearSelection2 True
7132     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7134     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7136     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7137     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7144     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7147     doc.ClearSelection2 True
7148     StartSketch "XY", Nothing, 0.02#
7149     p = LocalPoint(0.0#, 0.0#, 0.02#)
7150     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7151     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7153     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7154     EndEntity
7155     Require segment, "Sketch entity creation failed"
7156     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7158     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7160     doc.SketchManager.InsertSketch True
7161     Set feature = NewestFeature()
7162     Remember "0", feature
7163     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7166     doc.ClearSelection2 True
7167     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7169     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7171     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7172     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7180     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7183     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7185     doc.SketchManager.Insert3DSketch True
7186     p = Array(0.0#, 0.0#, 0.0#)
7187     q = Array(0.02#, 0.0#, 0.0#)
7188     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7189     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7191     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7192     EndEntity
7193     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7195     segment.ConstructionGeometry = False
7196     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7197     p = Array(0.02#, 0.0#, 0.0#)
7198     q = Array(0.02#, 0.02#, 0.01#)
7199     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7200     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7202     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7203     EndEntity
7204     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7206     segment.ConstructionGeometry = False
7207     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7209     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7211     doc.SketchManager.Insert3DSketch True
7212     Set feature = NewestFeature()
7213     Remember "path", feature
7214     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7215     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7217     doc.ClearSelection2 True
7218     StartSketch "YZ", Nothing, 0.0#
7219     p = LocalPoint(0.0#, 0.0#, 0.0#)
7220     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7221     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7223     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7224     EndEntity
7225     Require segment, "Sketch entity creation failed"
7226     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7228     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7230     doc.SketchManager.InsertSketch True
7231     Set feature = NewestFeature()
7232     Remember "profile", feature
7233     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7236     doc.ClearSelection2 True
7237     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7239     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7240     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7242     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7244     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7245     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7253     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7256     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7258     doc.SketchManager.Insert3DSketch True
7259     p = Array(0.0#, 0.0#, 0.0#)
7260     q = Array(0.02#, 0.0#, 0.0#)
7261     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7262     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7264     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7265     EndEntity
7266     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7268     segment.ConstructionGeometry = False
7269     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7270     p = Array(0.02#, 0.0#, 0.0#)
7271     q = Array(0.02#, 0.02#, 0.015#)
7272     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7273     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7275     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7276     EndEntity
7277     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7279     segment.ConstructionGeometry = False
7280     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7282     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7284     doc.SketchManager.Insert3DSketch True
7285     Set feature = NewestFeature()
7286     Remember "path", feature
7287     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7290     doc.ClearSelection2 True
7291     StartSketch "YZ", Nothing, 0.0#
7292     p = LocalPoint(0.0#, 0.0#, 0.0#)
7293     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7294     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7296     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7297     EndEntity
7298     Require segment, "Sketch entity creation failed"
7299     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7301     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7303     doc.SketchManager.InsertSketch True
7304     Set feature = NewestFeature()
7305     Remember "profile", feature
7306     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7309     doc.ClearSelection2 True
7310     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7312     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7313     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7315     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7317     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7318     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7327     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7330     doc.ClearSelection2 True
7331     StartSketch "XY", Nothing, 0.0#
7332     p = LocalPoint(0.0#, 0.0#, 0.0#)
7333     q = p
7334     p(0) = p(0) - 0.01#
7335     p(1) = p(1) - 0.015#
7336     q(0) = q(0) + 0.01#
7337     q(1) = q(1) + 0.015#
7338     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7339     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7341     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7342     EndEntity
7343     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7344     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7345     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7347     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7349     doc.SketchManager.InsertSketch True
7350     Set feature = NewestFeature()
7351     Remember "0", feature
7352     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7355     doc.ClearSelection2 True
7356     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7358     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7360     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7361     Remember "1", feature
7362     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7363     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7365     doc.ClearSelection2 True
7366     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7368     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7370     doc.GraphicsRedraw2
7371     Set feature = lastFeature
7372     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7381     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7384     doc.ClearSelection2 True
7385     StartSketch "XY", Nothing, 0.0#
7386     p = LocalPoint(0.0#, 0.0#, 0.0#)
7387     q = p
7388     p(0) = p(0) - 0.01#
7389     p(1) = p(1) - 0.015#
7390     q(0) = q(0) + 0.01#
7391     q(1) = q(1) + 0.015#
7392     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7393     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7395     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7396     EndEntity
7397     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7398     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7399     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7401     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7403     doc.SketchManager.InsertSketch True
7404     Set feature = NewestFeature()
7405     Remember "0", feature
7406     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7409     doc.ClearSelection2 True
7410     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7412     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7414     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7415     Remember "1", feature
7416     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7417     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7419     doc.ClearSelection2 True
7420     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7422     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7424     doc.GraphicsRedraw2
7425     Set feature = lastFeature
7426     Remember "2", feature
7427     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7428     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7430     doc.ClearSelection2 True
7431     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7433     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7435     doc.GraphicsRedraw2
7436     Set feature = lastFeature
7437     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7444     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7447     doc.ClearSelection2 True
7448     StartSketch "XY", Nothing, 0.0#
7449     p = LocalPoint(0.0#, 0.0#, 0.0#)
7450     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7451     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7453     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7454     EndEntity
7455     Require segment, "Sketch entity creation failed"
7456     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7458     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7460     doc.SketchManager.InsertSketch True
7461     Set feature = NewestFeature()
7462     Remember "0", feature
7463     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7466     doc.ClearSelection2 True
7467     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7469     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7471     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7472     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7480     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7483     doc.ClearSelection2 True
7484     StartSketch "XY", Nothing, 0.0#
7485     p = LocalPoint(0.0#, 0.0#, 0.0#)
7486     q = LocalPoint(0.1#, 0.06#, 0.0#)
7487     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7488     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7490     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7491     EndEntity
7492     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7493     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7494     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7496     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7498     doc.SketchManager.InsertSketch True
7499     Set feature = NewestFeature()
7500     Remember "0", feature
7501     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7504     doc.ClearSelection2 True
7505     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7506     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7514     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7517     doc.ClearSelection2 True
7518     StartSketch "XY", Nothing, 0.0#
7519     p = LocalPoint(0.0#, 0.0#, 0.0#)
7520     q = LocalPoint(0.1#, 0.06#, 0.0#)
7521     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7522     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7524     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7525     EndEntity
7526     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7527     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7528     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7530     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7532     doc.SketchManager.InsertSketch True
7533     Set feature = NewestFeature()
7534     Remember "0", feature
7535     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7538     doc.ClearSelection2 True
7539     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7540     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7549     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7552     doc.ClearSelection2 True
7553     StartSketch "XY", Nothing, 0.0#
7554     p = LocalPoint(0.0#, 0.0#, 0.0#)
7555     q = LocalPoint(0.1#, 0.06#, 0.0#)
7556     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7557     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7559     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7560     EndEntity
7561     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7562     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7563     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7565     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7567     doc.SketchManager.InsertSketch True
7568     Set feature = NewestFeature()
7569     Remember "0", feature
7570     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7573     doc.ClearSelection2 True
7574     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7575     Remember "1", feature
7576     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7579     doc.ClearSelection2 True
7580     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7581     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7582     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7591     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7594     doc.ClearSelection2 True
7595     StartSketch "XY", Nothing, 0.0#
7596     p = LocalPoint(0.0#, 0.0#, 0.0#)
7597     q = LocalPoint(0.1#, 0.06#, 0.0#)
7598     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7599     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7601     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7602     EndEntity
7603     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7604     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7605     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7607     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7609     doc.SketchManager.InsertSketch True
7610     Set feature = NewestFeature()
7611     Remember "0", feature
7612     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7615     doc.ClearSelection2 True
7616     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7617     Remember "1", feature
7618     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7621     doc.ClearSelection2 True
7622     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7623     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7624     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7633     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7636     doc.ClearSelection2 True
7637     StartSketch "XY", Nothing, 0.0#
7638     p = LocalPoint(0.0#, 0.0#, 0.0#)
7639     q = LocalPoint(0.1#, 0.06#, 0.0#)
7640     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7641     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7643     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7644     EndEntity
7645     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7646     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7647     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7649     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7651     doc.SketchManager.InsertSketch True
7652     Set feature = NewestFeature()
7653     Remember "0", feature
7654     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7657     doc.ClearSelection2 True
7658     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7659     Remember "1", feature
7660     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7663     doc.ClearSelection2 True
7664     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7665     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7666     Remember "2", feature
End Sub

Private Sub Build43()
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
7702     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7705     doc.ClearSelection2 True
7706     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7707     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7708     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7717     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7720     doc.ClearSelection2 True
7721     StartSketch "XY", Nothing, 0.0#
7722     p = LocalPoint(0.0#, 0.0#, 0.0#)
7723     q = LocalPoint(0.1#, 0.06#, 0.0#)
7724     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7725     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7727     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7728     EndEntity
7729     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7730     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7731     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7733     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7735     doc.SketchManager.InsertSketch True
7736     Set feature = NewestFeature()
7737     Remember "0", feature
7738     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7741     doc.ClearSelection2 True
7742     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7743     Remember "1", feature
7744     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7747     doc.ClearSelection2 True
7748     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7749     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7750     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7760     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7763     doc.ClearSelection2 True
7764     StartSketch "XY", Nothing, 0.0#
7765     p = LocalPoint(0.0#, 0.0#, 0.0#)
7766     q = LocalPoint(0.1#, 0.06#, 0.0#)
7767     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7768     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7770     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7771     EndEntity
7772     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7773     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7774     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7776     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7778     doc.SketchManager.InsertSketch True
7779     Set feature = NewestFeature()
7780     Remember "0", feature
7781     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7782     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7784     doc.ClearSelection2 True
7785     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7786     Remember "1", feature
7787     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7790     doc.ClearSelection2 True
7791     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7792     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7793     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7794     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7804     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7807     doc.ClearSelection2 True
7808     StartSketch "XY", Nothing, 0.0#
7809     p = LocalPoint(0.0#, 0.0#, 0.0#)
7810     q = LocalPoint(0.1#, 0.06#, 0.0#)
7811     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7812     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7814     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7815     EndEntity
7816     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7817     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7818     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7820     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7822     doc.SketchManager.InsertSketch True
7823     Set feature = NewestFeature()
7824     Remember "0", feature
7825     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7826     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7828     doc.ClearSelection2 True
7829     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7830     Remember "1", feature
7831     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7834     doc.ClearSelection2 True
7835     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7836     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7837     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7838     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7847     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7848     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7850     doc.ClearSelection2 True
7851     StartSketch "XY", Nothing, 0.0#
7852     p = LocalPoint(0.0#, 0.0#, 0.0#)
7853     q = LocalPoint(0.1#, 0.06#, 0.0#)
7854     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7855     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7857     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7858     EndEntity
7859     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7860     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7861     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7863     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7865     doc.SketchManager.InsertSketch True
7866     Set feature = NewestFeature()
7867     Remember "0", feature
7868     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7871     doc.ClearSelection2 True
7872     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7873     Remember "1", feature
7874     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7875     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7877     doc.ClearSelection2 True
7878     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7879     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7880     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7893     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7896     doc.ClearSelection2 True
7897     StartSketch "XY", Nothing, 0.0#
7898     p = LocalPoint(0.0#, 0.0#, 0.0#)
7899     q = LocalPoint(0.1#, 0.06#, 0.0#)
7900     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7901     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7903     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7904     EndEntity
7905     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7906     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7907     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7909     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7911     doc.SketchManager.InsertSketch True
7912     Set feature = NewestFeature()
7913     Remember "0", feature
7914     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7917     doc.ClearSelection2 True
7918     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7919     Remember "1", feature
7920     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7923     doc.ClearSelection2 True
7924     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7925     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7926     Set flangeEdges(0) = segment
7927     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7928     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7929     Set flangeEdges(1) = segment
7930     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7931     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7932     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7933     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7942     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7945     doc.ClearSelection2 True
7946     StartSketch "XY", Nothing, 0.0#
7947     p = LocalPoint(0.0#, 0.0#, 0.0#)
7948     q = LocalPoint(0.1#, 0.06#, 0.0#)
7949     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7950     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7952     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7953     EndEntity
7954     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7955     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7956     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7958     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7960     doc.SketchManager.InsertSketch True
7961     Set feature = NewestFeature()
7962     Remember "0", feature
7963     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7966     doc.ClearSelection2 True
7967     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7968     Remember "1", feature
7969     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7972     doc.ClearSelection2 True
7973     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7974     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7975     Set flangeEdges(0) = segment
7976     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7977     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7978     Set flangeEdges(1) = segment
7979     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7980     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7981     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7982     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7991     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7992     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7994     doc.ClearSelection2 True
7995     StartSketch "XY", Nothing, 0.0#
7996     p = LocalPoint(0.0#, 0.0#, 0.0#)
7997     q = LocalPoint(0.1#, 0.06#, 0.0#)
7998     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7999     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8001     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8002     EndEntity
8003     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8004     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8005     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8007     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8009     doc.SketchManager.InsertSketch True
8010     Set feature = NewestFeature()
8011     Remember "0", feature
8012     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8015     doc.ClearSelection2 True
8016     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8017     Remember "1", feature
8018     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8019     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8021     doc.ClearSelection2 True
8022     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8023     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8024     Set flangeEdges(0) = segment
8025     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8026     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8027     Set flangeEdges(1) = segment
8028     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8029     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8030     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8031     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8040     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8041     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8043     doc.ClearSelection2 True
8044     StartSketch "XY", Nothing, 0.0#
8045     p = LocalPoint(0.0#, 0.0#, 0.0#)
8046     q = LocalPoint(0.1#, 0.06#, 0.0#)
8047     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8048     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8050     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8051     EndEntity
8052     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8053     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8054     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8056     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8058     doc.SketchManager.InsertSketch True
8059     Set feature = NewestFeature()
8060     Remember "0", feature
8061     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8064     doc.ClearSelection2 True
8065     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8066     Remember "1", feature
8067     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8070     doc.ClearSelection2 True
8071     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8072     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8073     Set flangeEdges(0) = segment
8074     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8075     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8076     Set flangeEdges(1) = segment
8077     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8078     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8079     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8080     Remember "2", feature
End Sub

Private Sub Build53()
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
8116     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8119     doc.ClearSelection2 True
8120     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8121     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8122     Set flangeEdges(0) = segment
8123     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8124     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8125     Set flangeEdges(1) = segment
8126     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8127     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8128     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8129     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8138     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8139     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8141     doc.ClearSelection2 True
8142     StartSketch "XY", Nothing, 0.0#
8143     p = LocalPoint(0.0#, 0.0#, 0.0#)
8144     q = LocalPoint(0.1#, 0.06#, 0.0#)
8145     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8146     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8148     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8149     EndEntity
8150     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8151     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8152     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8154     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8156     doc.SketchManager.InsertSketch True
8157     Set feature = NewestFeature()
8158     Remember "0", feature
8159     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8160     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8162     doc.ClearSelection2 True
8163     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8164     Remember "1", feature
8165     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8166     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8168     doc.ClearSelection2 True
8169     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8170     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8171     Set flangeEdges(0) = segment
8172     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8173     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8174     Set flangeEdges(1) = segment
8175     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8176     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8177     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8178     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8187     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8188     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8190     doc.ClearSelection2 True
8191     StartSketch "XY", Nothing, 0.0#
8192     p = LocalPoint(0.0#, 0.0#, 0.0#)
8193     q = LocalPoint(0.1#, 0.06#, 0.0#)
8194     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8195     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8197     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8198     EndEntity
8199     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8200     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8201     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8203     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8205     doc.SketchManager.InsertSketch True
8206     Set feature = NewestFeature()
8207     Remember "0", feature
8208     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8209     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8211     doc.ClearSelection2 True
8212     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8213     Remember "1", feature
8214     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8215     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8217     doc.ClearSelection2 True
8218     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8219     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8220     Remember "2", feature
8221     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8224     doc.ClearSelection2 True
8225     p = Array(0.05#, 0.06#, 0.022#)
8226     p(2) = FlangeTop(p(2), 2, 1)
8227     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8228     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8237     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8240     doc.ClearSelection2 True
8241     StartSketch "XY", Nothing, 0.0#
8242     p = LocalPoint(0.0#, 0.0#, 0.0#)
8243     q = LocalPoint(0.1#, 0.06#, 0.0#)
8244     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8245     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8247     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8248     EndEntity
8249     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8250     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8251     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8253     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8255     doc.SketchManager.InsertSketch True
8256     Set feature = NewestFeature()
8257     Remember "0", feature
8258     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8261     doc.ClearSelection2 True
8262     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8263     Remember "1", feature
8264     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8267     doc.ClearSelection2 True
8268     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8269     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8270     Remember "2", feature
8271     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8272     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8274     doc.ClearSelection2 True
8275     p = Array(0.05#, 0.06#, 0.022#)
8276     p(2) = FlangeTop(p(2), 2, 1)
8277     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8278     Remember "3", feature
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
8326     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8329     doc.ClearSelection2 True
8330     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8331     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8332     Remember "2", feature
8333     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8334     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8336     doc.ClearSelection2 True
8337     p = Array(0.05#, 0.06#, 0.022#)
8338     p(2) = FlangeTop(p(2), 2, 1)
8339     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8340     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8349     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8352     doc.ClearSelection2 True
8353     StartSketch "XY", Nothing, 0.0#
8354     p = LocalPoint(0.0#, 0.0#, 0.0#)
8355     q = LocalPoint(0.1#, 0.06#, 0.0#)
8356     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8357     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8359     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8360     EndEntity
8361     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8362     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8363     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8365     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8367     doc.SketchManager.InsertSketch True
8368     Set feature = NewestFeature()
8369     Remember "0", feature
8370     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8371     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8373     doc.ClearSelection2 True
8374     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8375     Remember "1", feature
8376     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8379     doc.ClearSelection2 True
8380     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8381     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8382     Remember "2", feature
8383     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8386     doc.ClearSelection2 True
8387     p = Array(0.05#, 0.06#, 0.022#)
8388     p(2) = FlangeTop(p(2), 2, 1)
8389     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8390     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8399     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8400     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8402     doc.ClearSelection2 True
8403     StartSketch "XY", Nothing, 0.0#
8404     p = LocalPoint(0.0#, 0.0#, 0.0#)
8405     q = LocalPoint(0.1#, 0.06#, 0.0#)
8406     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8407     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8409     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8410     EndEntity
8411     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8412     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8413     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8415     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8417     doc.SketchManager.InsertSketch True
8418     Set feature = NewestFeature()
8419     Remember "0", feature
8420     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8421     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8423     doc.ClearSelection2 True
8424     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8425     Remember "1", feature
8426     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8429     doc.ClearSelection2 True
8430     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8431     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8432     Set flangeEdges(0) = segment
8433     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8434     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8435     Set flangeEdges(1) = segment
8436     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8437     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8438     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8439     Remember "2", feature
8440     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8443     doc.ClearSelection2 True
8444     Set feature = FoldedFlatPattern()
8445     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8454     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8455     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8457     doc.ClearSelection2 True
8458     StartSketch "XY", Nothing, 0.0#
8459     p = LocalPoint(0.0#, 0.0#, 0.0#)
8460     q = LocalPoint(0.1#, 0.06#, 0.0#)
8461     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8462     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8464     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8465     EndEntity
8466     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8467     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8468     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8470     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8472     doc.SketchManager.InsertSketch True
8473     Set feature = NewestFeature()
8474     Remember "0", feature
8475     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8478     doc.ClearSelection2 True
8479     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8480     Remember "1", feature
8481     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8482     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8484     doc.ClearSelection2 True
8485     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8486     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8487     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8496     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8499     doc.ClearSelection2 True
8500     StartSketch "XY", Nothing, 0.0#
8501     p = LocalPoint(0.0#, 0.0#, 0.0#)
8502     q = LocalPoint(0.1#, 0.06#, 0.0#)
8503     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8504     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8506     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8507     EndEntity
8508     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8509     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8510     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8512     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8514     doc.SketchManager.InsertSketch True
8515     Set feature = NewestFeature()
8516     Remember "0", feature
8517     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8518     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8520     doc.ClearSelection2 True
8521     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8522     Remember "1", feature
8523     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8524     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8526     doc.ClearSelection2 True
8527     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8528     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8529     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8538     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8539     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8541     doc.ClearSelection2 True
8542     StartSketch "XY", Nothing, 0.0#
8543     p = LocalPoint(0.0#, 0.0#, 0.0#)
8544     q = LocalPoint(0.1#, 0.06#, 0.0#)
8545     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8546     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8548     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8549     EndEntity
8550     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8551     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8552     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8554     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8556     doc.SketchManager.InsertSketch True
8557     Set feature = NewestFeature()
8558     Remember "0", feature
8559     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8562     doc.ClearSelection2 True
8563     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8564     Remember "1", feature
8565     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8568     doc.ClearSelection2 True
8569     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8570     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8571     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8580     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8583     doc.ClearSelection2 True
8584     StartSketch "XY", Nothing, 0.0#
8585     p = LocalPoint(0.0#, 0.0#, 0.0#)
8586     q = LocalPoint(0.1#, 0.06#, 0.0#)
8587     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8588     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8590     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8591     EndEntity
8592     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8593     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8594     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8596     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8598     doc.SketchManager.InsertSketch True
8599     Set feature = NewestFeature()
8600     Remember "0", feature
8601     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8602     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8604     doc.ClearSelection2 True
8605     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8606     Remember "1", feature
8607     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8610     doc.ClearSelection2 True
8611     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8612     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8613     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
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
8648     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8651     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8653     doc.ClearSelection2 True
8654     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8655     Set feature = BreakCornerFeature(0.003#)
8656     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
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
8691     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8692     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8694     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8696     doc.ClearSelection2 True
8697     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8698     Set feature = BreakCornerFeature(0.005#)
8699     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8707     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8710     doc.ClearSelection2 True
8711     StartSketch "XY", Nothing, 0.0#
8712     p = LocalPoint(0.0#, 0.0#, 0.0#)
8713     q = LocalPoint(0.1#, 0.06#, 0.0#)
8714     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8715     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8717     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8718     EndEntity
8719     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8720     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8721     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8723     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8725     doc.SketchManager.InsertSketch True
8726     Set feature = NewestFeature()
8727     Remember "0", feature
8728     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8731     doc.ClearSelection2 True
8732     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8733     Remember "1", feature
8734     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8737     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8739     doc.ClearSelection2 True
8740     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8741     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8742     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8743     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8744     Set feature = BreakCornerFeature(0.003#)
8745     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8754     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8755     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8757     doc.ClearSelection2 True
8758     StartSketch "XY", Nothing, 0.0#
8759     p = LocalPoint(0.0#, 0.0#, 0.0#)
8760     q = LocalPoint(0.1#, 0.06#, 0.0#)
8761     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8762     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8764     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8765     EndEntity
8766     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8767     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8768     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8770     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8772     doc.SketchManager.InsertSketch True
8773     Set feature = NewestFeature()
8774     Remember "0", feature
8775     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8778     doc.ClearSelection2 True
8779     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8780     Remember "1", feature
8781     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8782     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8784     doc.ClearSelection2 True
8785     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8786     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8788     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8789     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8800     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8803     doc.ClearSelection2 True
8804     StartSketch "XY", Nothing, 0.0#
8805     p = LocalPoint(0.0#, 0.0#, 0.0#)
8806     q = LocalPoint(0.1#, 0.06#, 0.0#)
8807     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8808     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8810     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8811     EndEntity
8812     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8813     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8814     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8816     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8818     doc.SketchManager.InsertSketch True
8819     Set feature = NewestFeature()
8820     Remember "0", feature
8821     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8824     doc.ClearSelection2 True
8825     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8826     Remember "1", feature
8827     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8830     doc.ClearSelection2 True
8831     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8832     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8834     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8835     Remember "hole", feature
8836     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8837     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8839     doc.ClearSelection2 True
8840     Set axis1 = WorldAxis(1, 0, 0)
8841     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8843     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8845     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8847     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8848     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8850     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8852     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8853     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8864     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8867     doc.ClearSelection2 True
8868     StartSketch "XY", Nothing, 0.0#
8869     p = LocalPoint(0.0#, 0.0#, 0.0#)
8870     q = LocalPoint(0.1#, 0.06#, 0.0#)
8871     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8872     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8874     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8875     EndEntity
8876     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8877     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8878     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8880     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8882     doc.SketchManager.InsertSketch True
8883     Set feature = NewestFeature()
8884     Remember "0", feature
8885     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8888     doc.ClearSelection2 True
8889     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8890     Remember "1", feature
8891     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8892     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8894     doc.ClearSelection2 True
8895     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8896     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8898     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8899     Remember "hole", feature
8900     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8903     doc.ClearSelection2 True
8904     Set axis1 = WorldAxis(1, 0, 0)
8905     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8907     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8909     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8911     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8912     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8914     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8916     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8917     Remember "pattern", feature
8918     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8921     doc.ClearSelection2 True
8922     Set feature = ReferencePlane("YZ", 0.05#)
8923     Remember "4", feature
8924     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8927     doc.ClearSelection2 True
8928     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8930     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8932     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8933     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8935     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8936     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8938     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8940     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8941     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8952     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8955     doc.ClearSelection2 True
8956     StartSketch "XY", Nothing, 0.0#
8957     p = LocalPoint(0.0#, 0.0#, 0.0#)
8958     q = LocalPoint(0.1#, 0.06#, 0.0#)
8959     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8960     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8962     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8963     EndEntity
8964     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8965     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8966     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8968     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8970     doc.SketchManager.InsertSketch True
8971     Set feature = NewestFeature()
8972     Remember "0", feature
8973     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8976     doc.ClearSelection2 True
8977     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8978     Remember "1", feature
8979     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8982     doc.ClearSelection2 True
8983     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8984     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8986     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8987     Remember "hole", feature
8988     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8991     doc.ClearSelection2 True
8992     Set axis1 = WorldAxis(1, 0, 0)
8993     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8995     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8997     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8999     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9000     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9002     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9004     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9005     Remember "pattern", feature
9006     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9007     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9009     doc.ClearSelection2 True
9010     Set feature = ReferencePlane("YZ", 0.05#)
9011     Remember "4", feature
9012     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9015     doc.ClearSelection2 True
9016     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9018     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9020     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9021     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9023     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9024     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9026     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9028     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9029     Remember "5", feature
9030     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9033     doc.ClearSelection2 True
9034     Set feature = FoldedFlatPattern()
9035     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9041     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9042     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9044     doc.ClearSelection2 True
9045     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9046     Set feature = InsertComponent("P01a", "block", transform, True)
9047     Remember "0", feature
9048     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9049     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9051     doc.ClearSelection2 True
9052     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9053     Set feature = InsertComponent("P02a", "ring", transform, False)
9054     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9060     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9063     doc.ClearSelection2 True
9064     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9065     Set feature = InsertComponent("P01a", "block", transform, True)
9066     Remember "0", feature
9067     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9070     doc.ClearSelection2 True
9071     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9072     Set feature = InsertComponent("P02a", "ring", transform, False)
9073     Remember "1", feature
9074     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9077     doc.ClearSelection2 True
9078     Set feature = components("block")
9079     Ground feature, False
9080     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9086     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9089     doc.ClearSelection2 True
9090     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9091     Set feature = InsertComponent("P01a", "block", transform, True)
9092     Remember "0", feature
9093     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9094     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9096     doc.ClearSelection2 True
9097     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9098     Set feature = InsertComponent("P02a", "ring", transform, False)
9099     Remember "1", feature
9100     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9103     doc.ClearSelection2 True
9104     Set feature = components("ring")
9105     Ground feature, True
9106     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9112     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9113     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9115     doc.ClearSelection2 True
9116     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9117     Set feature = InsertComponent("P01a", "block", transform, True)
9118     Remember "0", feature
9119     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9122     doc.ClearSelection2 True
9123     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9124     Set feature = InsertComponent("P02a", "ring", transform, False)
9125     Remember "1", feature
9126     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9129     doc.ClearSelection2 True
9130     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9132     feature.Visible = 0
9133     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9139     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9142     doc.ClearSelection2 True
9143     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9144     Set feature = InsertComponent("P01a", "block", transform, True)
9145     Remember "0", feature
9146     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9149     doc.ClearSelection2 True
9150     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9151     Set feature = InsertComponent("P02a", "ring", transform, False)
9152     Remember "1", feature
9153     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9156     doc.ClearSelection2 True
9157     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9159     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9160     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9166     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9167     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9169     doc.ClearSelection2 True
9170     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9171     Set feature = InsertComponent("P01a", "block", transform, True)
9172     Remember "0", feature
9173     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9176     doc.ClearSelection2 True
9177     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9178     Set feature = InsertComponent("P02a", "ring", transform, False)
9179     Remember "1", feature
9180     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9183     doc.ClearSelection2 True
9184     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9186     doc.ClearSelection2 True
9187     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9188     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9189     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9190     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9196     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9197     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9199     doc.ClearSelection2 True
9200     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9201     Set feature = InsertComponent("P01a", "block", transform, True)
9202     Remember "0", feature
9203     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9204     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9206     doc.ClearSelection2 True
9207     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9208     Set feature = InsertComponent("P02a", "ring", transform, False)
9209     Remember "1", feature
9210     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9213     doc.ClearSelection2 True
9214     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9216     doc.ClearSelection2 True
9217     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9218     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9219     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9220     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
9226     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9229     doc.ClearSelection2 True
9230     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9231     Set feature = InsertComponent("P01a", "block", transform, True)
9232     Remember "0", feature
9233     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9236     doc.ClearSelection2 True
9237     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9238     Set feature = InsertComponent("P02a", "ring", transform, False)
9239     Remember "1", feature
9240     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9243     doc.ClearSelection2 True
9244     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9246     doc.ClearSelection2 True
9247     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9248     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9249     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9250     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
9256     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9259     doc.ClearSelection2 True
9260     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9261     Set feature = InsertComponent("P01a", "block", transform, True)
9262     Remember "0", feature
9263     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9264     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9266     doc.ClearSelection2 True
9267     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9268     Set feature = InsertComponent("P02a", "ring", transform, False)
9269     Remember "1", feature
9270     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9273     doc.ClearSelection2 True
9274     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9276     doc.ClearSelection2 True
9277     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9278     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9279     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9280     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
9286     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9289     doc.ClearSelection2 True
9290     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9291     Set feature = InsertComponent("P01a", "block", transform, True)
9292     Remember "0", feature
9293     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9296     doc.ClearSelection2 True
9297     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9298     Set feature = InsertComponent("P02a", "ring", transform, False)
9299     Remember "1", feature
9300     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9303     doc.ClearSelection2 True
9304     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9306     doc.ClearSelection2 True
9307     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9308     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9309     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
9310     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
9316     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9319     doc.ClearSelection2 True
9320     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9321     Set feature = InsertComponent("P01a", "block", transform, True)
9322     Remember "0", feature
9323     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9326     doc.ClearSelection2 True
9327     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9328     Set feature = InsertComponent("P02a", "ring", transform, False)
9329     Remember "1", feature
9330     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9333     doc.ClearSelection2 True
9334     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9336     doc.ClearSelection2 True
9337     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9338     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9339     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9340     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9346     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9347     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9349     doc.ClearSelection2 True
9350     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9351     Set feature = InsertComponent("P03a", "P03a", transform, True)
9352     Remember "0", feature
9353     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9356     doc.ClearSelection2 True
9357     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9358     Set feature = InsertComponent("P16a", "P16a", transform, False)
9359     Remember "1", feature
9360     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9361     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9363     doc.ClearSelection2 True
9364     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9366     doc.ClearSelection2 True
9367     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9368     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9369     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9370     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9372     doc.ClearSelection2 True
9373     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9374     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9375     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9376     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9382     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9385     doc.ClearSelection2 True
9386     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9387     Set feature = InsertComponent("P03a", "P03a", transform, True)
9388     Remember "0", feature
9389     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9392     doc.ClearSelection2 True
9393     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9394     Set feature = InsertComponent("P16a", "P16a", transform, False)
9395     Remember "1", feature
9396     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9399     doc.ClearSelection2 True
9400     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9402     doc.ClearSelection2 True
9403     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9404     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9405     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9406     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9408     doc.ClearSelection2 True
9409     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9410     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9411     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9412     Remember "2", feature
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
9424     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9425     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9427     doc.ClearSelection2 True
9428     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9429     Set feature = InsertComponent("P01a", "P01a", transform, True)
9430     Remember "0", feature
9431     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9432     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9434     doc.ClearSelection2 True
9435     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9436     Set feature = InsertComponent("P16a", "P16a", transform, False)
9437     Remember "1", feature
9438     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9441     doc.ClearSelection2 True
9442     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9443     tangentTry = 0
9444     tangentAlign = 1
9445     tangentLog = ""
9446     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9448         doc.ClearSelection2 True
9449         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9450         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9451         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9452         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9453         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9454         If tangentOk Then Exit Do
9455         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9456         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9458         doc.EditUndo2 1
9459         tangentAlign = 1 - tangentAlign
9460         tangentTry = tangentTry + 1
    Loop
9462     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9463     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9464     Remember "2", feature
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
9476     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9479     doc.ClearSelection2 True
9480     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9481     Set feature = InsertComponent("P01a", "P01a", transform, True)
9482     Remember "0", feature
9483     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9484     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9486     doc.ClearSelection2 True
9487     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9488     Set feature = InsertComponent("P16a", "P16a", transform, False)
9489     Remember "1", feature
9490     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9491     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9493     doc.ClearSelection2 True
9494     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9495     tangentTry = 0
9496     tangentAlign = 0
9497     tangentLog = ""
9498     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9500         doc.ClearSelection2 True
9501         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9502         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9503         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9504         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9505         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9506         If tangentOk Then Exit Do
9507         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9508         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9510         doc.EditUndo2 1
9511         tangentAlign = 1 - tangentAlign
9512         tangentTry = tangentTry + 1
    Loop
9514     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9515     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9516     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9525     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9528     doc.ClearSelection2 True
9529     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9530     Set feature = InsertComponent("P01a", "block", transform, True)
9531     Remember "0", feature
9532     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9535     doc.ClearSelection2 True
9536     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9537     Set feature = InsertComponent("P02a", "ring", transform, False)
9538     Remember "1", feature
9539     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9542     doc.ClearSelection2 True
9543     Set axis1 = WorldAxis(1, 0, 0)
9544     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9546     doc.ClearSelection2 True
9547     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9549     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9551     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9553     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9555     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9557     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9559     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9560     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9569     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9570     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9572     doc.ClearSelection2 True
9573     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9574     Set feature = InsertComponent("P01a", "block", transform, True)
9575     Remember "0", feature
9576     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9579     doc.ClearSelection2 True
9580     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9581     Set feature = InsertComponent("P02a", "ring", transform, False)
9582     Remember "1", feature
9583     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9586     doc.ClearSelection2 True
9587     Set axis1 = WorldAxis(1, 0, 0)
9588     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9590     doc.ClearSelection2 True
9591     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9593     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9595     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9597     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9599     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9601     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9603     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9604     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
9610     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9613     doc.ClearSelection2 True
9614     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9615     Set feature = InsertComponent("P01a", "block", transform, True)
9616     Remember "0", feature
9617     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9620     doc.ClearSelection2 True
9621     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9622     Set feature = InsertComponent("P02a", "ring", transform, False)
9623     Remember "1", feature
9624     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9627     doc.ClearSelection2 True
9628     AddConfigurationState "second", Array("ring"), "master"
9629     Set feature = lastFeature
9630     Remember "2", feature
End Sub

Private Sub Build92()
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
9650     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9653     doc.ClearSelection2 True
9654     AddConfigurationState "second", Array("ring"), "second"
9655     Set feature = lastFeature
9656     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
9662     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9665     doc.ClearSelection2 True
9666     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9667     Set feature = InsertComponent("P01a", "block", transform, True)
9668     Remember "0", feature
9669     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9672     doc.ClearSelection2 True
9673     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9674     Set feature = InsertComponent("P02a", "ring", transform, False)
9675     Remember "1", feature
9676     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9679     doc.ClearSelection2 True
9680     AddDisplayStateState "View1", Array("ring"), "Default"
9681     Set feature = lastFeature
9682     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9688     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9691     doc.ClearSelection2 True
9692     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9693     Set feature = InsertComponent("P01a", "block", transform, True)
9694     Remember "0", feature
9695     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9698     doc.ClearSelection2 True
9699     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9700     Set feature = InsertComponent("P02a", "ring", transform, False)
9701     Remember "1", feature
9702     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9703     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9705     doc.ClearSelection2 True
9706     AddDisplayStateState "View1", Array("ring"), "View1"
9707     Set feature = lastFeature
9708     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9715     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9718     doc.ClearSelection2 True
9719     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9720     Set feature = InsertComponent("P01a", "block", transform, True)
9721     Remember "0", feature
9722     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9725     doc.ClearSelection2 True
9726     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9727     Set feature = InsertComponent("P02a", "ring", transform, False)
9728     Remember "1", feature
9729     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9732     doc.ClearSelection2 True
9733     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9735     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9737     doc.GraphicsRedraw2
9738     Set feature = lastFeature
9739     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9746     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9749     doc.ClearSelection2 True
9750     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9751     Set feature = InsertComponent("P01a", "block", transform, True)
9752     Remember "0", feature
9753     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9754     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9756     doc.ClearSelection2 True
9757     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9758     Set feature = InsertComponent("P02a", "ring", transform, False)
9759     Remember "1", feature
9760     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9763     doc.ClearSelection2 True
9764     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9766     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9768     doc.GraphicsRedraw2
9769     Set feature = lastFeature
9770     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9777     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9778     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9780     doc.ClearSelection2 True
9781     StartSketch "XZ", Nothing, 0.0#
9782     p = LocalPoint(0.0#, 0.0#, 0.0#)
9783     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9784     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9786     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9787     EndEntity
9788     Require segment, "Sketch entity creation failed"
9789     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9791     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9793     doc.SketchManager.InsertSketch True
9794     Set feature = NewestFeature()
9795     Remember "axis_circle", feature
9796     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9797     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9799     doc.ClearSelection2 True
9800     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9801     Remember "curve", feature
9802     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9803     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9805     doc.ClearSelection2 True
9806     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9807     Remember "profile_plane", feature
9808     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9809     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9811     doc.ClearSelection2 True
9812     StartSketchOnFeature Ref("profile_plane")
9813     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9814     VerifyProfilePlane
9815     ProfileCentre p
9816     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9817     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9819     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9820     EndEntity
9821     Require segment, "Sketch entity creation failed"
9822     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9823     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9825     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9827     doc.SketchManager.InsertSketch True
9828     Set feature = NewestFeature()
9829     Remember "profile", feature
9830     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9833     doc.ClearSelection2 True
9834     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9836     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9837     Set feature = Ref("curve")
9838     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9840     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9841     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9848     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9851     doc.ClearSelection2 True
9852     StartSketch "XZ", Nothing, 0.0#
9853     p = LocalPoint(0.0#, 0.0#, 0.0#)
9854     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9855     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9857     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9858     EndEntity
9859     Require segment, "Sketch entity creation failed"
9860     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9862     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9864     doc.SketchManager.InsertSketch True
9865     Set feature = NewestFeature()
9866     Remember "axis_circle", feature
9867     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9868     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9870     doc.ClearSelection2 True
9871     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9872     Remember "curve", feature
9873     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9876     doc.ClearSelection2 True
9877     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9878     Remember "profile_plane", feature
9879     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9880     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9882     doc.ClearSelection2 True
9883     StartSketchOnFeature Ref("profile_plane")
9884     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9885     VerifyProfilePlane
9886     ProfileCentre p
9887     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9888     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9890     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9891     EndEntity
9892     Require segment, "Sketch entity creation failed"
9893     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9894     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9896     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9898     doc.SketchManager.InsertSketch True
9899     Set feature = NewestFeature()
9900     Remember "profile", feature
9901     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9902     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9904     doc.ClearSelection2 True
9905     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9907     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9908     Set feature = Ref("curve")
9909     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9911     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9912     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9919     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9922     doc.ClearSelection2 True
9923     StartSketch "XZ", Nothing, 0.0#
9924     p = LocalPoint(0.0#, 0.0#, 0.0#)
9925     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9926     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9928     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9929     EndEntity
9930     Require segment, "Sketch entity creation failed"
9931     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9933     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9935     doc.SketchManager.InsertSketch True
9936     Set feature = NewestFeature()
9937     Remember "axis_circle", feature
9938     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9941     doc.ClearSelection2 True
9942     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9943     Remember "curve", feature
9944     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9947     doc.ClearSelection2 True
9948     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9949     Remember "profile_plane", feature
9950     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9951     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9953     doc.ClearSelection2 True
9954     StartSketchOnFeature Ref("profile_plane")
9955     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9956     VerifyProfilePlane
9957     ProfileCentre p
9958     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9959     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9961     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9962     EndEntity
9963     Require segment, "Sketch entity creation failed"
9964     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9965     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9967     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9969     doc.SketchManager.InsertSketch True
9970     Set feature = NewestFeature()
9971     Remember "profile", feature
9972     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9975     doc.ClearSelection2 True
9976     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9978     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9979     Set feature = Ref("curve")
9980     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9982     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9983     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9990     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9991     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9993     doc.ClearSelection2 True
9994     StartSketch "XZ", Nothing, 0.0#
9995     p = LocalPoint(0.0#, 0.0#, 0.0#)
9996     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9997     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9999     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10000     EndEntity
10001     Require segment, "Sketch entity creation failed"
10002     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10004     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10006     doc.SketchManager.InsertSketch True
10007     Set feature = NewestFeature()
10008     Remember "axis_circle", feature
10009     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10012     doc.ClearSelection2 True
10013     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10014     Remember "curve", feature
10015     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10018     doc.ClearSelection2 True
10019     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10020     Remember "profile_plane", feature
10021     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10024     doc.ClearSelection2 True
10025     StartSketchOnFeature Ref("profile_plane")
10026     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10027     VerifyProfilePlane
10028     ProfileCentre p
10029     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10030     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10032     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10033     EndEntity
10034     Require segment, "Sketch entity creation failed"
10035     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10036     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10038     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10040     doc.SketchManager.InsertSketch True
10041     Set feature = NewestFeature()
10042     Remember "profile", feature
10043     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10046     doc.ClearSelection2 True
10047     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10049     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10050     Set feature = Ref("curve")
10051     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10053     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10054     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10061     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10064     doc.ClearSelection2 True
10065     StartSketch "XZ", Nothing, 0.0#
10066     p = LocalPoint(0.0#, 0.0#, 0.0#)
10067     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10068     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10070     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10071     EndEntity
10072     Require segment, "Sketch entity creation failed"
10073     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10075     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10077     doc.SketchManager.InsertSketch True
10078     Set feature = NewestFeature()
10079     Remember "axis_circle", feature
10080     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10083     doc.ClearSelection2 True
10084     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10085     Remember "curve", feature
10086     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10089     doc.ClearSelection2 True
10090     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10091     Remember "profile_plane", feature
10092     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10095     doc.ClearSelection2 True
10096     StartSketchOnFeature Ref("profile_plane")
10097     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10098     VerifyProfilePlane
10099     ProfileCentre p
10100     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10101     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10103     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10104     EndEntity
10105     Require segment, "Sketch entity creation failed"
10106     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10107     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10109     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10111     doc.SketchManager.InsertSketch True
10112     Set feature = NewestFeature()
10113     Remember "profile", feature
10114     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10117     doc.ClearSelection2 True
10118     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10120     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10121     Set feature = Ref("curve")
10122     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10124     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10125     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10132     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10133     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10135     doc.ClearSelection2 True
10136     StartSketch "XZ", Nothing, 0.0#
10137     p = LocalPoint(0.0#, 0.0#, 0.0#)
10138     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10139     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10141     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10142     EndEntity
10143     Require segment, "Sketch entity creation failed"
10144     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10146     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10148     doc.SketchManager.InsertSketch True
10149     Set feature = NewestFeature()
10150     Remember "axis_circle", feature
10151     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10154     doc.ClearSelection2 True
10155     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10156     Remember "curve", feature
10157     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10160     doc.ClearSelection2 True
10161     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10162     Remember "profile_plane", feature
10163     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10166     doc.ClearSelection2 True
10167     StartSketchOnFeature Ref("profile_plane")
10168     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10169     VerifyProfilePlane
10170     ProfileCentre p
10171     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10172     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10174     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10175     EndEntity
10176     Require segment, "Sketch entity creation failed"
10177     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10178     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10180     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10182     doc.SketchManager.InsertSketch True
10183     Set feature = NewestFeature()
10184     Remember "profile", feature
10185     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10188     doc.ClearSelection2 True
10189     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10191     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10192     Set feature = Ref("curve")
10193     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10195     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10196     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10203     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10204     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10206     doc.ClearSelection2 True
10207     StartSketch "XZ", Nothing, 0.0#
10208     p = LocalPoint(0.0#, 0.0#, 0.0#)
10209     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10210     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10212     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10213     EndEntity
10214     Require segment, "Sketch entity creation failed"
10215     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10217     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10219     doc.SketchManager.InsertSketch True
10220     Set feature = NewestFeature()
10221     Remember "axis_circle", feature
10222     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10223     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10225     doc.ClearSelection2 True
10226     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10227     Remember "curve", feature
10228     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10231     doc.ClearSelection2 True
10232     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10233     Remember "profile_plane", feature
10234     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10237     doc.ClearSelection2 True
10238     StartSketchOnFeature Ref("profile_plane")
10239     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10240     VerifyProfilePlane
10241     ProfileCentre p
10242     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10243     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10245     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10246     EndEntity
10247     Require segment, "Sketch entity creation failed"
10248     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10249     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10251     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10253     doc.SketchManager.InsertSketch True
10254     Set feature = NewestFeature()
10255     Remember "profile", feature
10256     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10259     doc.ClearSelection2 True
10260     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10262     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10263     Set feature = Ref("curve")
10264     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10266     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10267     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10274     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10277     doc.ClearSelection2 True
10278     StartSketch "XZ", Nothing, 0.0#
10279     p = LocalPoint(0.0#, 0.0#, 0.0#)
10280     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10281     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10283     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10284     EndEntity
10285     Require segment, "Sketch entity creation failed"
10286     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10288     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10290     doc.SketchManager.InsertSketch True
10291     Set feature = NewestFeature()
10292     Remember "axis_circle", feature
10293     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10296     doc.ClearSelection2 True
10297     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10298     Remember "curve", feature
10299     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10302     doc.ClearSelection2 True
10303     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10304     Remember "profile_plane", feature
10305     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10308     doc.ClearSelection2 True
10309     StartSketchOnFeature Ref("profile_plane")
10310     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10311     VerifyProfilePlane
10312     ProfileCentre p
10313     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10314     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10316     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10317     EndEntity
10318     Require segment, "Sketch entity creation failed"
10319     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10320     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10322     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10324     doc.SketchManager.InsertSketch True
10325     Set feature = NewestFeature()
10326     Remember "profile", feature
10327     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10330     doc.ClearSelection2 True
10331     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10333     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10334     Set feature = Ref("curve")
10335     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10337     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10338     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10347     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10350     doc.ClearSelection2 True
10351     StartSketch "XZ", Nothing, 0.0#
10352     p = LocalPoint(0.0#, 0.0#, 0.0#)
10353     q = LocalPoint(0.04#, 0.0#, 0.0#)
10354     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10355     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10357     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10358     EndEntity
10359     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10361     segment.ConstructionGeometry = False
10362     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10363     p = LocalPoint(0.04#, 0.0#, 0.0#)
10364     q = LocalPoint(0.04#, 0.0#, 0.005#)
10365     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10366     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10368     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10369     EndEntity
10370     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10372     segment.ConstructionGeometry = False
10373     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10374     p = LocalPoint(0.04#, 0.0#, 0.005#)
10375     q = LocalPoint(0.005#, 0.0#, 0.005#)
10376     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10377     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10379     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10380     EndEntity
10381     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10383     segment.ConstructionGeometry = False
10384     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10385     p = LocalPoint(0.005#, 0.0#, 0.005#)
10386     q = LocalPoint(0.005#, 0.0#, 0.03#)
10387     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10388     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10390     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10391     EndEntity
10392     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10394     segment.ConstructionGeometry = False
10395     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10396     p = LocalPoint(0.005#, 0.0#, 0.03#)
10397     q = LocalPoint(0.0#, 0.0#, 0.03#)
10398     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10399     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10401     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10402     EndEntity
10403     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10405     segment.ConstructionGeometry = False
10406     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10407     p = LocalPoint(0.0#, 0.0#, 0.03#)
10408     q = LocalPoint(0.0#, 0.0#, 0.0#)
10409     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10410     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10412     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10413     EndEntity
10414     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10416     segment.ConstructionGeometry = False
10417     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10419     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10421     doc.SketchManager.InsertSketch True
10422     Set feature = NewestFeature()
10423     Remember "0", feature
10424     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10425     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10427     doc.ClearSelection2 True
10428     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10430     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10432     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10433     Remember "1", feature
10434     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10437     doc.ClearSelection2 True
10438     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10439     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10441     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10442     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10447     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10448     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10450     doc.ClearSelection2 True
10451     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10452     Set feature = doc
10453     Remember "0", feature
End Sub
