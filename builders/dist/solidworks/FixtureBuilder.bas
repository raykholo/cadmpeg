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

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2095     direction(axisIndex) = side
2096     bodies = SolidBodies()
2097     first = True
2098     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2100         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2101         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2106         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2107         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2113     measured = MeasuredVolume()
2114     tolerance = 0.0001 * Abs(expected)
2115     If tolerance < 0.05 Then tolerance = 0.05
2116     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2117     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2122     measured = MeasuredExtreme(axisIndex, side)
2123     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2124     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2125     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2130     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2131     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2132     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2137     Set feature = FindFeature("SheetMetal")
2138     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2140     Set sheetData = feature.GetDefinition()
2141     Require sheetData, "Sheet-Metal feature data unavailable"
2142     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2147             Set allowance = sheetData.GetCustomBendAllowance()
2148             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2150             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2152             measured = allowance.KFactor
    End Select
2154     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2155     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2159     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2160     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2166     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2168         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2169         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2171         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2173         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2176     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2178     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2179     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2189     baseRoute = ""
2190     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2191     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2192     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2194     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2195     If Not feature Is Nothing Then
2196         baseRoute = "insert"
2197         Set BaseFlangeFeature = feature
2198         Exit Function
    End If
2200     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2204     RecordMitigation "baseflange-doc-example", True, True
2205     PrepareBaseFlange profileFeature, kFactor, False
2206     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2208     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2209     If Not feature Is Nothing Then
2210         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2212         Set sheet = FindFeature("SheetMetal")
2213         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2215         Set sheetData = sheet.GetDefinition()
2216         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2218         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2220         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2222         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2224         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2226         sheetData.ReleaseSelectionAccess
2227         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2228         baseRoute = "insert"
2229         Set BaseFlangeFeature = feature
2230         Exit Function
    End If
2232     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2234     RecordMitigation "baseflange-featuredata", True, True
2235     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2236     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2238     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2239     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2241     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2243     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2246     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2248         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2250         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2253         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2256     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2258     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2260     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2262     Set feature = doc.FeatureManager.CreateFeature(baseData)
2263     If Not feature Is Nothing Then
2264         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2265         baseRoute = "featuredata"
2266         Set BaseFlangeFeature = feature
2267         Exit Function
    End If
2269     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2270     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2276     Set flange = FindFeature("SMBaseFlange")
2277     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2279     Set baseFlangeData = flange.GetDefinition()
2280     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2282     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2283     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2285         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2287         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2290         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2292         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2295     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2297     baseFlangeData.ReleaseSelectionAccess
2298     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2299     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2304     near = MeasuredExtreme(axisIndex, -side)
2305     far = MeasuredExtreme(axisIndex, side)
2306     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2307         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2309         BaseFlangeSide = "wrong"
    Else
2311         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2316     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2321     doc.EditUndo2 1
2322     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2331     Set profileFeature = lastFeature
2332     Require profileFeature, "Base flange profileFeature sketch missing"
2333     origin = planeOffset * 1000#
2334     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2336     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2337     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2338     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2339     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2341         RecordMitigation "baseflange-thicken-reverse", True, True
2342         BaseFlangeUndo
2343         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2344         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2345         If verdict = "ok" Then
2346             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2348             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2351             RecordMitigation "baseflange-reverse-direction", True, True
2352             BaseFlangeUndo
2353             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2354             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2355             If verdict = "ok" Then
2356                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2358                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2361                 RecordMitigation "baseflange-modify-reverse", True, True
2362                 BaseFlangeUndo
2363                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2364                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2365                 For Each member In Array("ReverseThickness", "ReverseDirection")
2366                     If verdict = "ok" Then Exit For
2367                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2368                     FlipBuiltBaseFlange CStr(member), tried
2369                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2370                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2371                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2372                         FlipBuiltBaseFlange CStr(member), tried
2373                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2376                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2377                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2381     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2382     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2391     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2393     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2394     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2396     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2398     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2400     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2402     Set profileSketch = doc.SketchManager.ActiveSketch
2403     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2405     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2406     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2407     If IsArray(spanStart) Then
2408         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2409         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2410         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2414         doc.ClearSelection2 True
2415         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2417         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2419         segments = profileSketch.GetSketchSegments()
2420         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2421         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2423         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2425         Set endPoint = profileLine.GetEndPoint2()
2426         Require startPoint, "Converted flange edge has no start point"
2427         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2429         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2431         pb = Array(endPoint.X, endPoint.Y, 0#)
2432         count = 4
    End If
2434     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2435     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2436     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2437     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2438     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2439     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2440     For i = 0 To count - 2
2441         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2442         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2444         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2445         EndEntity
2446         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2449     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2451     doc.SketchManager.InsertSketch True
2452     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2456     Set flangeEdges(0) = edge
2457     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2458     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2466     ReDim edges(count - 1)
2467     ReDim sketches(count - 1)
2468     For i = 0 To count - 1
2469         Set edges(i) = flangeEdges(i)
2470         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2473     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2474     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2475     edgeList = edges
2476     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2478     result = flangeData.AddEdges(edgeList, sketchList)
2479     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2481     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2483     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2485     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2487     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2489     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2491     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2493     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2495     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2497     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2499     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2500     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2502         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2504         flangeData.UseReliefRatio = (reliefMode = 1)
2505         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2507             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2510             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2512             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2516     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2517     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2519     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2520     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2522     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2523     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2524         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2526     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
2530     If reliefType = swCornerTearRelief Then Exit Sub
    stepLabel = currentIdentity & ": SlotLength"
2532     If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Object, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long, readback As String
2542     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2544     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2546     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2547     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2549     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2551     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2552     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2556         RecordMitigation "corner-relief-body-scope", True, True
2557         bodyList = SolidBodies()
2558         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2559         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2561         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2563         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2564         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2565         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2566         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2568         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2569         If reliefError = swCornerReliefError_InvalidBody Then
2570             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2572             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2573             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2575             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2577         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2579     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2580     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2581     For index = LBound(corners) To UBound(corners)
2582         Set cornerItem = corners(index)
2583         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2585             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
2587             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
2589             cornerItem.SlotWidth = sizeValue
        End If
    Next index
    ' Round 9 probe candidates for the read-back (field, 34.4.0: GetCornerAtIndex with a Variant holder died with Err 13, type mismatch):
    ' the holder declared As Object, the size read from the corner objects CollectAllCorners returned, or no read-back at all.
2594     readback = probeCandidate
2595     If Len(readback) = 0 Then readback = "getcorner-as-object"
2596     callInputs = callInputs & " readback=" & readback
2597     If readback = "getcorner-as-object" Then
2598         For index = 0 To UBound(corners) - LBound(corners)
2599             Set holder = Nothing
    stepLabel = currentIdentity & ": GetCornerAtIndex"
2601             reliefError = cornerData.GetCornerAtIndex(index, holder)
2602             If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2603             Set cornerItem = holder
2604             CheckCornerSize cornerItem, index, reliefType, sizeValue
        Next index
    ElseIf readback = "collected-corners-readback" Then
2607         For index = LBound(corners) To UBound(corners)
2608             Set cornerItem = corners(index)
2609             CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
        Next index
    End If
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2613     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2614     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2615     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2625     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2627     b = edge.GetEndVertex().GetPoint()
2628     length = PointDistance(a, b)
2629     If kind = "width" Then
2630         If PointDistance(corner, b) < 0.000000001 Then
2631             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2633             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2635         startAt = firstValue: endAt = firstValue + secondValue
    Else
2637         k = 0
2638         For i = 1 To 2
2639             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2641         If b(k) < a(k) Then
2642             swap = a: a = b: b = swap
        End If
2644         startAt = firstValue: endAt = length - secondValue
    End If
2646     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2647     For i = 0 To 2
2648         unit(i) = (b(i) - a(i)) / length
2649         startPoint(i) = a(i) + unit(i) * startAt
2650         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2652     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2659     first = LBound(matrix)
2660     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2661     length = Sqr(du * du + dv * dv)
2662     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2663     nu = -dv / length: nv = du / length
2664     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2665     If component * side < 0 Then
2666         nu = -nu: nv = -nv: component = -component
    End If
2668     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2669     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The side of the hem is information, not a verdict: a hem rolls over the edge, so the + extreme along the hem axis rises
    ' by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse values). The one thing that does prove a wrong
    ' fold: a hem requested toward + the axis that left that extreme alone.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
2679     candidate = probeCandidate
2680     If Len(candidate) = 0 Then candidate = "reverse-false"
2681     reverseSide = (Right$(candidate, 12) = "reverse-true")
2682     before = MeasuredExtreme(hemAxis, 1)
2683     target(0) = x: target(1) = y: target(2) = z
2684     If Left$(candidate, 15) = "edge-other-face" Then
2685         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2688     doc.ClearSelection2 True
2689     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2690     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2692     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2693     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2695     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2696     after = MeasuredExtreme(hemAxis, 1)
2697     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-")
2698     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side (information): " & noteText & "; " & callInputs
2699     If hemSide > 0 And Not (after > before + 0.001) Then Err.Raise 5, , "Hem requested toward + the axis did not raise the " & Mid$("XYZ", hemAxis + 1, 1) & "+ extreme (" & noteText & "): " & callInputs
2700     probeNote = noteText
2701     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2706     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2707     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2708         RecordMitigation "hem-edge-at-flange-top", False, True
2709         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2714     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2724     matrix = view.ModelToViewTransform.ArrayData
2725     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2726     first = LBound(matrix)
2727     For i = 0 To 5
2728         ones = 0
2729         zeros = 0
2730         For j = 0 To 2
2731             If i < 3 Then
2732                 value = CDbl(matrix(first + 3 * i + j))
            Else
2734                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2736             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2737             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2739         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2741     For i = 0 To 2
2742         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2749     first = LBound(matrix)
2750     For j = 0 To 2
2751         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2753     For i = 0 To 2
2754         For j = 0 To 2
2755             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2758     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2762     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2770     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2775     For i = 0 To 2
2776         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2778     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2784     stored = record(key)
2785     If convert = 0 Then
2786         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2788         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2799     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2801     matrix = view.ModelToViewTransform.ArrayData
2802     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2804     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2805     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2806     Set found = New Collection
2807     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2809         Set curve = entity.GetCurve()
2810         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2812             If curve.IsLine() Then
2813                 Set record = CreateObject("Scripting.Dictionary")
2814                 record("kind") = "line"
2815                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2817                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2819                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2821                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2824                 parameters = curve.CircleParams
2825                 Set record = CreateObject("Scripting.Dictionary")
2826                 record("kind") = "circle"
2827                 Set record("entity") = entity
2828                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2830                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2835     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2836     chosen = -1
2837     For convert = 0 To 1
2838         ok = True
2839         For Each record In found
2840             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2841             If record("kind") = "line" Then
2842                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2845         If ok Then
2846             chosen = convert
2847             Exit For
        End If
    Next convert
2850     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2851     spaceName = IIf(chosen = 0, "model", "view")
2852     For Each record In found
2853         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2854         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2856     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2862     For Each record In records
2863         If record("kind") = "line" Then
2864             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2865                 Set PlanSingle = record
2866                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2875     For Each record In records
2876         If record("kind") = "circle" Then
2877             If NearFlat(record("a"), point) Then
2878                 Set PlanReference = record
2879                 Exit Function
            End If
        End If
    Next record
2883     For Each record In records
2884         If record("kind") = "line" Then
2885             a = record("a")
2886             b = record("b")
2887             runX = b(0) - a(0)
2888             runY = b(1) - a(1)
2889             size = Sqr(runX * runX + runY * runY)
2890             If size > 0.000000001 Then
2891                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2892                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2893                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2894                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2895                         Set PlanReference = record
2896                         Exit Function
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
2908     dx = second(0) - first(0)
2909     dy = second(1) - first(1)
2910     length = Sqr(dx * dx + dy * dy)
2911     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2912     Set lineRecord = PlanSingle(records, first, second)
2913     If Not lineRecord Is Nothing Then
2914         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2916         DimensionPlan.Add lineRecord
2917         Exit Function
    End If
2919     Set one = PlanReference(records, first, dx / length, dy / length)
2920     Set two = PlanReference(records, second, dx / length, dy / length)
2921     If one Is Nothing Or two Is Nothing Then Exit Function
2922     If one Is two Then Exit Function
2923     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2925     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2927     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2931     On Error GoTo Failed
2932     Pick entity, appendSelection, 0
2933     TryPick = True
2934     Exit Function
Failed:
2936     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2943     doc.ClearSelection2 True
2944     If source Is Nothing Then
2945         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2947         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2950         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2952         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2954         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2956     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2958     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2960     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2961         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2963         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2965         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2967         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2968         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2970     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2976     For Each record In plan
2977         If Len(kinds) > 0 Then kinds = kinds & "+"
2978         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
2981     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
2983     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2985     doc.ClearSelection2 True
2986     Set pickView = view
2987     i = 0
2988     For Each record In plan
2989         If Not TryPick(record("entity"), i > 0) Then
2990             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
2992             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2993             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2995         i = i + 1
    Next record
2997     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2999     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3001     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3003     Set display = doc.AddDimension2(textX, textY, 0#)
3004     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3006     Set dimensionValue = display.GetDimension2(0)
3007     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3009     measured = dimensionValue.SystemValue / 0.001
3010     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3012     doc.ClearSelection2 True
3013     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3019     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3021     Set view = drawingInterface.GetFirstView()
3022     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3024         Set display = view.GetFirstDisplayDimension5()
3025         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3027             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3028             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3030             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3032             If seen.Exists(key) Then
3033                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3036                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3039             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3042         Set view = view.GetNextView()
    Loop
3044     For i = LBound(expected) To UBound(expected)
3045         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3047         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3048         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3050             seen.Remove key
        Else
3052             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3056     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3057     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3068     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3070     Set sheetObject = drawingInterface.GetCurrentSheet()
3071     Require sheetObject, "The new drawing has no current sheet"
3072     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3074     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3075     labels = Array("base", "vertical", "beside")
3076     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3077     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3078     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3079     For k = 0 To 2
3080         Set activeView = views(k)
3081         axes(k) = ViewDrop(activeView)
3082         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3084         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3086     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3087     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3088     ReDim expected(UBound(dims))
3089     For index = 0 To UBound(dims)
3090         dimensionItem = dims(index)
3091         expected(index) = CDbl(dimensionItem(0))
3092         chosenView = -1
3093         For k = 0 To 2
3094             If Not cacheDone(k) Then
3095                 Set activeView = views(k)
3096                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3097                 cacheDone(k) = True
            End If
3099             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3100             If Not plan Is Nothing Then
3101                 chosenView = k
3102                 Exit For
            End If
        Next k
3105         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3106         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3108         outline = activeView.GetOutline()
3109         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3110         text = ""
    stepLabel = currentIdentity & ": Count"
3112         For k = 0 To plan.Count - 1
3113             If k > 0 Then text = text & " + "
3114             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3117         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3119     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3126     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3128     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3129     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3131     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3132     If Err.Number = 0 Then SaveFile path
3133     failureNumber = Err.Number
3134     failure = Err.Description
3135     failingStep = stepLabel
3136     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3138     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3139     stepLabel = failingStep
3140     On Error GoTo 0
3141     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3142     stepLabel = currentIdentity & ": DXF file check"
3143     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3145     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3147     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3149     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3154     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3155     Set BreakCornerFeature = NewestFeature()
3156     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3158     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3164     Set FoldedFlatPattern = FindFeature("FlatPattern")
3165     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3167     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3168     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3169     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3181     along = distance: across = distance * Tan(angle)
3182     If wantFlipped Then
3183         wanted = across: other = along
    Else
3185         wanted = along: other = across
    End If
3187     flipBit = wantFlipped
3188     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3190         doc.ClearSelection2 True
3191         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3192         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3194         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3195         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3196         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3198         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3199         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3200         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3201         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3202         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3204         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3206         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3208         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3209         flipBit = Not flipBit
    Next attempt
3211     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3212     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3219     RecordMitigation "fillet3-variable-doc-example", True, True
3220     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3222     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3224         doc.ClearSelection2 True
3225         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3228     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3229     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3240     RecordMitigation "fillet-variable-featuredata", True, True
3241     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3242     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3243     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3245     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3247     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3248     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3250     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3251     Set edgeArray(0) = edge
3252     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3254     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3256     count = filletData.FilletItemsCount
3257     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3259         RecordMitigation "fillet-variable-access-selections", True, True
3260         firstCount = count
3261         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3262         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3264         accessed = filletData.AccessSelections(doc, Nothing)
3265         failureNumber = Err.Number
3266         failure = Err.Description
3267         Err.Clear
3268         On Error GoTo 0
3269         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3273             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3274             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3276         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3278         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3280         count = filletData.FilletItemsCount
3281         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3283             If accessed Then filletData.ReleaseSelectionAccess
3284             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3286         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3289     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3291     Set ends(1) = edge.GetEndVertex()
3292     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3294         Set filletItem = filletData.GetFilletItemAtIndex(index)
3295         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3296         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3298         point = filletItem.GetPoint()
3299         failure = Err.Description
3300         If Err.Number <> 0 Then point = Empty
3301         Err.Clear
3302         On Error GoTo 0
3303         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3304         matched = -1
3305         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3307             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3309         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3310         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3311         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3313         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3316     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3318     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3319     If VariableFilletFeatureData Is Nothing Then
3320         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3322         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
3327     If value Then
3328         YesNo = "True"
    Else
3330         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3339     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3341     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3343     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3344     If selected Or after = before + 1 Then
3345         If Not selected Then
3346             RecordMitigation "feature-select2-false-but-selected", True, True
3347             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3349         Exit Sub
    End If
3351     If Len(byNameType) > 0 Then
3352         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3354         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3356         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3357             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3358             Exit Sub
        End If
    End If
3361     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3367     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3368     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3370         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3372         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3374         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3375         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3376         If grew = 1 Then
3377             If i > 0 Then
3378                 RecordMitigation "start-point-select-type", True, True
3379                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3381             SelectStartPoint = CStr(kinds(i))
3382             Exit Function
        End If
    Next i
3385     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3391     If candidate Is Nothing Then
3392         Set made = NewestFeature()
    Else
3394         Set made = candidate
    End If
3396     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3398     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3400     shown = made.Name
3401     For Each piece In Split(LCase$(wanted), "|")
3402         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3404     If shown = beforeName Or Not found Then
3405         stepLabel = currentIdentity & ": " & apiName
3406         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3408     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3413     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3415     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3419     If returned Then Exit Sub
3420     RecordMitigation "variable-helix-call-returned-false", False, True
3421     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3429     Set helixData = helix.GetDefinition()
3430     If helixData Is Nothing Then
3431         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3432         Exit Sub
    End If
3434     pitchCount = "n/a"
3435     If wantVariable Then
3436         pitchCount = "unreadable"
3437         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3439         pitchCount = CStr(helixData.PitchCount)
3440         If Err.Number <> 0 Then pitchCount = "unreadable"
3441         Err.Clear
3442         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3445     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3447     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3452     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3453     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3455         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3457     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3459         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3461     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3463         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3465     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3466     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3473     doc.ClearSelection2 True
3474     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3475     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3477     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3478     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3479     HelixReadBack made, expected, label, False
3480     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 10 candidates: HeightAndPitch with each region's
    ' cumulative height (the mean pitch of a region times its revolutions), or PitchAndRevolution with its revolutions; the sketch
    ' selected by Select2 or by name.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long, byHeight As Boolean
    Dim total As Double, argument As Double
3489     chosen = probeCandidate
3490     If Not IsVariableCandidate(chosen) Then chosen = "height-pitch-cumulative-height"
3491     byHeight = (Left$(chosen, 12) = "height-pitch")
3492     If byHeight Then defined = swHelixDefinedBy_HeightAndPitch Else defined = swHelixDefinedBy_PitchAndRevolution
    stepLabel = currentIdentity & ": ClearSelection2"
3494     doc.ClearSelection2 True
3495     If Right$(chosen, 14) = "sketch-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3497         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3499         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch " & sketchFeature.Name & " could not be selected by name" & SelectionSummary()
    Else
3501         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
3503     beforeName = NewestName()
3504     If IsVariableCandidate(probeCandidate) Then probeNote = chosen & ": Helixdef " & CStr(defined) & ", region argument " & IIf(byHeight, "cumulative height", "revolutions")
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3506     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3508     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3509     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3510         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3511         If byHeight Then argument = total Else argument = regions(3 * i)
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3513         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(argument, regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3516     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3517     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3518     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3519     Set BuildVariableHelix = made
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3524     IsVariableCandidate = (itemName = "height-pitch-cumulative-height" Or itemName = "revolution-pitch-revolutions" Or itemName = "height-pitch-sketch-by-name" Or itemName = "revolution-pitch-sketch-by-name")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3533     Set reference = curveFeature.GetSpecificFeature2()
3534     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3536     Set firstEdge = reference.GetFirstSegment()
3537     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3539     Set curveObject = firstEdge.GetCurve()
3540     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3542     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3544     values = curveObject.Evaluate2(startParameter, 1)
3545     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3546     first = LBound(values)
3547     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3548     For i = 0 To 2
3549         helixStart(i) = CDbl(values(first + i))
3550         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3552     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3553     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3554     For i = 0 To 2
3555         helixTangent(i) = helixTangent(i) / length
    Next i
3557     helixStartKnown = True
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3564     doc.SketchManager.Insert3DSketch True
3565     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
3566     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
3568     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
3569     EndEntity
3570     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3572     doc.SketchManager.Insert3DSketch True
3573     Set sketchFeature = NewestFeature()
3574     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3576     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3578     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3580     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
3582     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
3590     CurveStart curveFeature
3591     note = ""
3592     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
3593     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
3595     chosen = probeCandidate
3596     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
3598     doc.ClearSelection2 True
3599     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3600     first = swRefPlaneReferenceConstraint_Perpendicular
3601     second = swRefPlaneReferenceConstraint_Coincident
3602     If chosen = "origin-on-curve" Then
3603         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
3604         second = 0
3605         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
3607         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
3609         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
3611     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
3612     If chosen = probeCandidate Then probeNote = chosen & ": " & how
3613     summary = SelectionSummary()
3614     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3616     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
3617     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3618     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
3623     If helixStartKnown Then
3624         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
3626         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double
3634     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
3636     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
3637     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
3638     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
3639     first = LBound(matrix)
3640     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
3641     If dotValue > 1# Then dotValue = 1#
3642     If dotValue < 0.000000000001 Then
3643         angle = 1.5707963267949
    Else
3645         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
3647     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
3649     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
3650     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3656     doc.ClearSelection2 True
3657     sketchPlane = "on_plane"
3658     Require planeFeature, "Profile plane was not built"
3659     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3661     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3663     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3668     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3669     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3670     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3677     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3679     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3681     Set centrePoint = circleSegment.GetCenterPoint2()
3682     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3684     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3686     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3688     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3690     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3692     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3693     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3695     doc.SketchAddConstraints "sgATPIERCE"
3696     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3697     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3699     doc.ClearSelection2 True
3700     Exit Sub
Skipped:
3702     reason = Err.Description
3703     On Error Resume Next
3704     RecordMitigation "pierce-relation-skipped", True, True
3705     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3706     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3708     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3712     Select Case index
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
3824     Select Case index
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
3936     Select Case index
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
3948     Select Case index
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
4060     checkFailures = ""
4061     checkReport = ""
4062     Select Case index
        Case 0
4064             ExpectVolume 6000.0#
4065             ExpectBound 0, -1, -10.0#
4066             ExpectBound 1, -1, -15.0#
4067             ExpectBound 2, -1, 0.0#
4068             ExpectBound 0, 1, 10.0#
4069             ExpectBound 1, 1, 15.0#
4070             ExpectBound 2, 1, 10.0#
        Case 1
4072             ExpectVolume 7200.0#
4073             ExpectBound 0, -1, -10.0#
4074             ExpectBound 1, -1, -15.0#
4075             ExpectBound 2, -1, 0.0#
4076             ExpectBound 0, 1, 10.0#
4077             ExpectBound 1, 1, 15.0#
4078             ExpectBound 2, 1, 12.0#
        Case 2
4080             ExpectVolume 62831.85#
4081             ExpectBound 0, -1, -30.0#
4082             ExpectBound 1, -1, -30.0#
4083             ExpectBound 2, -1, 0.0#
4084             ExpectBound 0, 1, 30.0#
4085             ExpectBound 1, 1, 30.0#
4086             ExpectBound 2, 1, 40.0#
        Case 3
4088             ExpectVolume 47123.89#
4089             ExpectBound 2, -1, 0.0#
4090             ExpectBound 2, 1, 40.0#
        Case 4
4092             ExpectVolume 5803.65#
4093             ExpectBound 0, -1, -10.0#
4094             ExpectBound 1, -1, -15.0#
4095             ExpectBound 2, -1, 0.0#
4096             ExpectBound 0, 1, 10.0#
4097             ExpectBound 1, 1, 15.0#
4098             ExpectBound 2, 1, 10.0#
        Case 5
4100             ExpectVolume 5671.7#
4101             ExpectBound 0, -1, -10.0#
4102             ExpectBound 1, -1, -15.0#
4103             ExpectBound 2, -1, 0.0#
4104             ExpectBound 0, 1, 10.0#
4105             ExpectBound 1, 1, 15.0#
4106             ExpectBound 2, 1, 10.0#
        Case 6
4108             ExpectVolume 5991.42#
4109             ExpectBound 0, -1, -10.0#
4110             ExpectBound 1, -1, -15.0#
4111             ExpectBound 2, -1, 0.0#
4112             ExpectBound 0, 1, 10.0#
4113             ExpectBound 1, 1, 15.0#
4114             ExpectBound 2, 1, 10.0#
        Case 7
4116             ExpectVolume 5980.69#
4117             ExpectBound 0, -1, -10.0#
4118             ExpectBound 1, -1, -15.0#
4119             ExpectBound 2, -1, 0.0#
4120             ExpectBound 0, 1, 10.0#
4121             ExpectBound 1, 1, 15.0#
4122             ExpectBound 2, 1, 10.0#
        Case 8
4124             ExpectVolume 5982.83#
4125             ExpectBound 0, -1, -10.0#
4126             ExpectBound 1, -1, -15.0#
4127             ExpectBound 2, -1, 0.0#
4128             ExpectBound 0, 1, 10.0#
4129             ExpectBound 1, 1, 15.0#
4130             ExpectBound 2, 1, 10.0#
        Case 9
4132             ExpectBound 0, -1, -10.0#
4133             ExpectBound 1, -1, -15.0#
4134             ExpectBound 2, -1, 0.0#
4135             ExpectBound 0, 1, 10.0#
4136             ExpectBound 1, 1, 15.0#
4137             ExpectBound 2, 1, 10.0#
        Case 10
4139             ExpectBound 0, -1, -10.0#
4140             ExpectBound 1, -1, -15.0#
4141             ExpectBound 2, -1, 0.0#
4142             ExpectBound 0, 1, 10.0#
4143             ExpectBound 1, 1, 15.0#
4144             ExpectBound 2, 1, 10.0#
        Case 11
4146             ExpectVolume 5990.0#
4147             ExpectBound 0, -1, -10.0#
4148             ExpectBound 1, -1, -15.0#
4149             ExpectBound 2, -1, 0.0#
4150             ExpectBound 0, 1, 10.0#
4151             ExpectBound 1, 1, 15.0#
4152             ExpectBound 2, 1, 10.0#
        Case 12
4154             ExpectVolume 5977.5#
4155             ExpectBound 0, -1, -10.0#
4156             ExpectBound 1, -1, -15.0#
4157             ExpectBound 2, -1, 0.0#
4158             ExpectBound 0, 1, 10.0#
4159             ExpectBound 1, 1, 15.0#
4160             ExpectBound 2, 1, 10.0#
        Case 13
4162             ExpectVolume 5980.0#
4163             ExpectBound 0, -1, -10.0#
4164             ExpectBound 1, -1, -15.0#
4165             ExpectBound 2, -1, 0.0#
4166             ExpectBound 0, 1, 10.0#
4167             ExpectBound 1, 1, 15.0#
4168             ExpectBound 2, 1, 10.0#
        Case 14
4170             ExpectVolume 5980.0#
4171             ExpectBound 0, -1, -10.0#
4172             ExpectBound 1, -1, -15.0#
4173             ExpectBound 2, -1, 0.0#
4174             ExpectBound 0, 1, 10.0#
4175             ExpectBound 1, 1, 15.0#
4176             ExpectBound 2, 1, 10.0#
        Case 15
4178             ExpectVolume 5976.91#
4179             ExpectBound 0, -1, -10.0#
4180             ExpectBound 1, -1, -15.0#
4181             ExpectBound 2, -1, 0.0#
4182             ExpectBound 0, 1, 10.0#
4183             ExpectBound 1, 1, 15.0#
4184             ExpectBound 2, 1, 10.0#
        Case 16
4186             ExpectVolume 5976.91#
4187             ExpectBound 0, -1, -10.0#
4188             ExpectBound 1, -1, -15.0#
4189             ExpectBound 2, -1, 0.0#
4190             ExpectBound 0, 1, 10.0#
4191             ExpectBound 1, 1, 15.0#
4192             ExpectBound 2, 1, 10.0#
        Case 17
4194             ExpectVolume 2098.5#
4195             ExpectBound 0, -1, -10.0#
4196             ExpectBound 1, -1, -15.0#
4197             ExpectBound 2, -1, 0.0#
4198             ExpectBound 0, 1, 10.0#
4199             ExpectBound 1, 1, 15.0#
4200             ExpectBound 2, 1, 10.0#
        Case 18
4202             ExpectVolume 2672.0#
4203             ExpectBound 0, -1, -10.0#
4204             ExpectBound 1, -1, -15.0#
4205             ExpectBound 2, -1, 0.0#
4206             ExpectBound 0, 1, 10.0#
4207             ExpectBound 1, 1, 15.0#
4208             ExpectBound 2, 1, 10.0#
        Case 19
4210             ExpectVolume 11623.01#
4211             ExpectBound 0, -1, 0.0#
4212             ExpectBound 1, -1, 0.0#
4213             ExpectBound 2, -1, 0.0#
4214             ExpectBound 0, 1, 60.0#
4215             ExpectBound 1, 1, 40.0#
4216             ExpectBound 2, 1, 5.0#
        Case 20
4218             ExpectVolume 11497.35#
4219             ExpectBound 0, -1, 0.0#
4220             ExpectBound 1, -1, 0.0#
4221             ExpectBound 2, -1, 0.0#
4222             ExpectBound 0, 1, 60.0#
4223             ExpectBound 1, 1, 40.0#
4224             ExpectBound 2, 1, 5.0#
        Case 21
4226             ExpectVolume 13288.94#
4227             ExpectBound 0, -1, -30.0#
4228             ExpectBound 1, -1, -30.0#
4229             ExpectBound 2, -1, 0.0#
4230             ExpectBound 0, 1, 30.0#
4231             ExpectBound 1, 1, 30.0#
4232             ExpectBound 2, 1, 5.0#
        Case 22
4234             ExpectVolume 13006.19#
4235             ExpectBound 0, -1, -30.0#
4236             ExpectBound 1, -1, -30.0#
4237             ExpectBound 2, -1, 0.0#
4238             ExpectBound 0, 1, 30.0#
4239             ExpectBound 1, 1, 30.0#
4240             ExpectBound 2, 1, 5.0#
        Case 23
4242             ExpectVolume 6250.0#
4243             ExpectBound 0, -1, -10.0#
4244             ExpectBound 1, -1, -20.0#
4245             ExpectBound 2, -1, 0.0#
4246             ExpectBound 0, 1, 10.0#
4247             ExpectBound 1, 1, 20.0#
4248             ExpectBound 2, 1, 10.0#
        Case 24
4250             ExpectVolume 6300.0#
4251             ExpectBound 0, -1, -10.0#
4252             ExpectBound 1, -1, -20.0#
4253             ExpectBound 2, -1, 0.0#
4254             ExpectBound 0, 1, 10.0#
4255             ExpectBound 1, 1, 20.0#
4256             ExpectBound 2, 1, 10.0#
        Case 25
4258             ExpectVolume 825.71#
        Case 26
4260             ExpectVolume 1290.17#
        Case 27
4262             ExpectBound 0, -1, -10.0#
4263             ExpectBound 1, -1, -10.0#
4264             ExpectBound 2, -1, 0.0#
4265             ExpectBound 0, 1, 10.0#
4266             ExpectBound 1, 1, 10.0#
4267             ExpectBound 2, 1, 30.0#
        Case 28
4269             ExpectBound 0, -1, -10.0#
4270             ExpectBound 1, -1, -10.0#
4271             ExpectBound 2, -1, 0.0#
4272             ExpectBound 0, 1, 10.0#
4273             ExpectBound 1, 1, 10.0#
4274             ExpectBound 2, 1, 40.0#
        Case 29
4276             ExpectVolume 6000.0#
4277             ExpectSize 0, 20.0#
4278             ExpectSize 1, 30.0#
4279             ExpectSize 2, 10.0#
        Case 30
4281             ExpectVolume 9375.0#
4282             ExpectSize 0, 25.0#
4283             ExpectSize 1, 30.0#
4284             ExpectSize 2, 12.5#
        Case 31
4286             ExpectVolume 392.7#
4287             ExpectBound 0, -1, -5.0#
4288             ExpectBound 1, -1, -5.0#
4289             ExpectBound 2, -1, 15.0#
4290             ExpectBound 0, 1, 5.0#
4291             ExpectBound 1, 1, 5.0#
4292             ExpectBound 2, 1, 20.0#
        Case 32
4294             ExpectVolume 392.7#
4295             ExpectBound 0, -1, -5.0#
4296             ExpectBound 1, -1, -5.0#
4297             ExpectBound 2, -1, 20.0#
4298             ExpectBound 0, 1, 5.0#
4299             ExpectBound 1, 1, 5.0#
4300             ExpectBound 2, 1, 25.0#
        Case 33
4302             ExpectVolume 299.43#
        Case 34
4304             ExpectVolume 318.09#
        Case 35
4306             ExpectVolume 6000.0#
4307             ExpectBound 0, -1, -10.0#
4308             ExpectBound 1, -1, -15.0#
4309             ExpectBound 2, -1, 0.0#
4310             ExpectBound 0, 1, 10.0#
4311             ExpectBound 1, 1, 15.0#
4312             ExpectBound 2, 1, 10.0#
        Case 36
4314             ExpectVolume 6000.0#
4315             ExpectBound 0, -1, -10.0#
4316             ExpectBound 1, -1, -15.0#
4317             ExpectBound 2, -1, 0.0#
4318             ExpectBound 0, 1, 10.0#
4319             ExpectBound 1, 1, 15.0#
4320             ExpectBound 2, 1, 10.0#
        Case 37
4322             ExpectVolume 392.7#
4323             ExpectSize 0, 5.0#
4324             ExpectSize 1, 5.0#
4325             ExpectSize 2, 20.0#
        Case 38
4327             ExpectVolume 12000.0#
4328             ExpectBound 0, -1, 0.0#
4329             ExpectBound 1, -1, 0.0#
4330             ExpectBound 2, -1, 0.0#
4331             ExpectBound 0, 1, 100.0#
4332             ExpectBound 1, 1, 60.0#
4333             ExpectBound 2, 1, 2.0#
4334             ExpectSheet "bend_radius", 1.0#
4335             ExpectSheet "k_factor", 0.44#
4336             ExpectSheet "thickness", 2.0#
        Case 39
4338             ExpectVolume 15000.0#
4339             ExpectBound 0, -1, 0.0#
4340             ExpectBound 1, -1, 0.0#
4341             ExpectBound 2, -1, 0.0#
4342             ExpectBound 0, 1, 100.0#
4343             ExpectBound 1, 1, 60.0#
4344             ExpectBound 2, 1, 2.5#
4345             ExpectSheet "bend_radius", 1.0#
4346             ExpectSheet "k_factor", 0.44#
4347             ExpectSheet "thickness", 2.5#
        Case 40
4349             ExpectVolume 15428.32#
4350             ExpectBound 0, -1, 0.0#
4351             ExpectBound 1, -1, 0.0#
4352             ExpectBound 2, -1, 0.0#
4353             ExpectBound 0, 1, 100.0#
4354             ExpectBound 2, 1, 20.0#
4355             ExpectSheet "bend_radius", 1.0#
4356             ExpectSheet "k_factor", 0.44#
4357             ExpectSheet "thickness", 2.0#
        Case 41
4359             ExpectVolume 16428.32#
4360             ExpectBound 0, -1, 0.0#
4361             ExpectBound 1, -1, 0.0#
4362             ExpectBound 2, -1, 0.0#
4363             ExpectBound 0, 1, 100.0#
4364             ExpectBound 2, 1, 25.0#
4365             ExpectSheet "bend_radius", 1.0#
4366             ExpectSheet "k_factor", 0.44#
4367             ExpectSheet "thickness", 2.0#
        Case 42
4369             ExpectSheet "bend_radius", 1.0#
4370             ExpectSheet "k_factor", 0.44#
4371             ExpectSheet "thickness", 2.0#
        Case 43
4373             ExpectSheet "bend_radius", 1.0#
4374             ExpectSheet "k_factor", 0.44#
4375             ExpectSheet "thickness", 2.0#
        Case 44
4377             ExpectSheet "bend_radius", 1.0#
4378             ExpectSheet "k_factor", 0.44#
4379             ExpectSheet "thickness", 2.0#
        Case 45
4381             ExpectBound 0, -1, 0.0#
4382             ExpectBound 1, -1, 0.0#
4383             ExpectBound 2, -1, 0.0#
4384             ExpectBound 0, 1, 100.0#
4385             ExpectBound 2, 1, 20.0#
4386             ExpectSheet "bend_radius", 1.0#
4387             ExpectSheet "k_factor", 0.44#
4388             ExpectSheet "thickness", 2.0#
        Case 46
4390             ExpectBound 0, -1, 0.0#
4391             ExpectBound 1, -1, 0.0#
4392             ExpectBound 2, -1, 0.0#
4393             ExpectBound 0, 1, 100.0#
4394             ExpectBound 2, 1, 20.0#
4395             ExpectSheet "bend_radius", 1.0#
4396             ExpectSheet "k_factor", 0.44#
4397             ExpectSheet "thickness", 2.0#
        Case 47
4399             ExpectVolume 15428.32#
4400             ExpectBound 0, -1, 0.0#
4401             ExpectBound 1, -1, 0.0#
4402             ExpectBound 2, -1, 0.0#
4403             ExpectBound 0, 1, 100.0#
4404             ExpectBound 2, 1, 20.0#
4405             ExpectSheet "bend_radius", 1.0#
4406             ExpectSheet "k_factor", 0.44#
4407             ExpectSheet "thickness", 2.0#
        Case 49
4409             ExpectBound 0, -1, 0.0#
4410             ExpectBound 1, -1, 0.0#
4411             ExpectBound 2, -1, 0.0#
4412             ExpectBound 2, 1, 20.0#
4413             ExpectSheet "bend_radius", 1.0#
4414             ExpectSheet "k_factor", 0.44#
4415             ExpectSheet "thickness", 2.0#
        Case 50
4417             ExpectBound 0, -1, 0.0#
4418             ExpectBound 1, -1, 0.0#
4419             ExpectBound 2, -1, 0.0#
4420             ExpectBound 2, 1, 20.0#
4421             ExpectSheet "bend_radius", 1.0#
4422             ExpectSheet "k_factor", 0.44#
4423             ExpectSheet "thickness", 2.0#
        Case 51
4425             ExpectBound 0, -1, 0.0#
4426             ExpectBound 1, -1, 0.0#
4427             ExpectBound 2, -1, 0.0#
4428             ExpectBound 2, 1, 20.0#
4429             ExpectSheet "bend_radius", 1.0#
4430             ExpectSheet "k_factor", 0.44#
4431             ExpectSheet "thickness", 2.0#
        Case 52
4433             ExpectBound 0, -1, 0.0#
4434             ExpectBound 1, -1, 0.0#
4435             ExpectBound 2, -1, 0.0#
4436             ExpectBound 2, 1, 20.0#
4437             ExpectSheet "bend_radius", 1.0#
4438             ExpectSheet "k_factor", 0.44#
4439             ExpectSheet "thickness", 2.0#
        Case 53
4441             ExpectBound 0, -1, 0.0#
4442             ExpectBound 1, -1, 0.0#
4443             ExpectBound 2, -1, 0.0#
4444             ExpectBound 2, 1, 20.0#
4445             ExpectSheet "bend_radius", 1.0#
4446             ExpectSheet "k_factor", 0.44#
4447             ExpectSheet "thickness", 2.0#
        Case 54
4449             ExpectBound 0, -1, 0.0#
4450             ExpectBound 1, -1, 0.0#
4451             ExpectBound 2, -1, 0.0#
4452             ExpectBound 2, 1, 20.0#
4453             ExpectSheet "bend_radius", 1.0#
4454             ExpectSheet "k_factor", 0.44#
4455             ExpectSheet "thickness", 2.0#
        Case 55
4457             ExpectVolume 16970.8#
4458             ExpectSheet "bend_radius", 1.0#
4459             ExpectSheet "k_factor", 0.44#
4460             ExpectSheet "thickness", 2.0#
        Case 56
4462             ExpectVolume 17027.88#
4463             ExpectSheet "bend_radius", 1.0#
4464             ExpectSheet "k_factor", 0.44#
4465             ExpectSheet "thickness", 2.0#
        Case 60
4467             ExpectVolume 16970.8#
4468             ExpectSheet "bend_radius", 1.0#
4469             ExpectSheet "k_factor", 0.44#
4470             ExpectSheet "thickness", 2.0#
        Case 61
4472             ExpectSheet "bend_radius", 1.0#
4473             ExpectSheet "k_factor", 0.44#
4474             ExpectSheet "thickness", 2.0#
        Case 62
4476             ExpectBound 0, -1, 0.0#
4477             ExpectBound 1, -1, 0.0#
4478             ExpectBound 2, -1, 0.0#
4479             ExpectBound 2, 1, 20.0#
4480             ExpectSheet "bend_radius", 1.0#
4481             ExpectSheet "k_factor", 0.44#
4482             ExpectSheet "thickness", 2.0#
        Case 63
4484             ExpectVolume 15428.32#
4485             ExpectSheet "bend_radius", 1.0#
4486             ExpectSheet "k_factor", 0.44#
4487             ExpectSheet "thickness", 2.0#
        Case 64
4489             ExpectVolume 15428.32#
4490             ExpectSheet "bend_radius", 1.0#
4491             ExpectSheet "k_factor", 0.44#
4492             ExpectSheet "thickness", 2.0#
        Case 65
4494             ExpectVolume 15428.32#
4495             ExpectSheet "bend_radius", 1.0#
4496             ExpectSheet "k_factor", 0.44#
4497             ExpectSheet "thickness", 2.0#
        Case 66
4499             ExpectVolume 15428.32#
4500             ExpectSheet "bend_radius", 1.0#
4501             ExpectSheet "k_factor", 0.44#
4502             ExpectSheet "thickness", 2.0#
        Case 67
4504             ExpectVolume 11996.14#
4505             ExpectBound 0, -1, 0.0#
4506             ExpectBound 1, -1, 0.0#
4507             ExpectBound 2, -1, 0.0#
4508             ExpectBound 0, 1, 100.0#
4509             ExpectBound 1, 1, 60.0#
4510             ExpectBound 2, 1, 2.0#
4511             ExpectSheet "bend_radius", 1.0#
4512             ExpectSheet "k_factor", 0.44#
4513             ExpectSheet "thickness", 2.0#
        Case 68
4515             ExpectVolume 11989.27#
4516             ExpectBound 0, -1, 0.0#
4517             ExpectBound 1, -1, 0.0#
4518             ExpectBound 2, -1, 0.0#
4519             ExpectBound 0, 1, 100.0#
4520             ExpectBound 1, 1, 60.0#
4521             ExpectBound 2, 1, 2.0#
4522             ExpectSheet "bend_radius", 1.0#
4523             ExpectSheet "k_factor", 0.44#
4524             ExpectSheet "thickness", 2.0#
        Case 69
4526             ExpectVolume 11984.55#
4527             ExpectBound 0, -1, 0.0#
4528             ExpectBound 1, -1, 0.0#
4529             ExpectBound 2, -1, 0.0#
4530             ExpectBound 0, 1, 100.0#
4531             ExpectBound 1, 1, 60.0#
4532             ExpectBound 2, 1, 2.0#
4533             ExpectSheet "bend_radius", 1.0#
4534             ExpectSheet "k_factor", 0.44#
4535             ExpectSheet "thickness", 2.0#
        Case 70
4537             ExpectVolume 11943.45#
4538             ExpectBound 0, -1, 0.0#
4539             ExpectBound 1, -1, 0.0#
4540             ExpectBound 2, -1, 0.0#
4541             ExpectBound 0, 1, 100.0#
4542             ExpectBound 1, 1, 60.0#
4543             ExpectBound 2, 1, 2.0#
4544             ExpectSheet "bend_radius", 1.0#
4545             ExpectSheet "k_factor", 0.44#
4546             ExpectSheet "thickness", 2.0#
        Case 71
4548             ExpectVolume 11830.35#
4549             ExpectBound 0, -1, 0.0#
4550             ExpectBound 1, -1, 0.0#
4551             ExpectBound 2, -1, 0.0#
4552             ExpectBound 0, 1, 100.0#
4553             ExpectBound 1, 1, 60.0#
4554             ExpectBound 2, 1, 2.0#
4555             ExpectSheet "bend_radius", 1.0#
4556             ExpectSheet "k_factor", 0.44#
4557             ExpectSheet "thickness", 2.0#
        Case 72
4559             ExpectVolume 11660.71#
4560             ExpectBound 0, -1, 0.0#
4561             ExpectBound 1, -1, 0.0#
4562             ExpectBound 2, -1, 0.0#
4563             ExpectBound 0, 1, 100.0#
4564             ExpectBound 1, 1, 60.0#
4565             ExpectBound 2, 1, 2.0#
4566             ExpectSheet "bend_radius", 1.0#
4567             ExpectSheet "k_factor", 0.44#
4568             ExpectSheet "thickness", 2.0#
        Case 73
4570             ExpectVolume 11660.71#
4571             ExpectBound 0, -1, 0.0#
4572             ExpectBound 1, -1, 0.0#
4573             ExpectBound 2, -1, 0.0#
4574             ExpectBound 0, 1, 100.0#
4575             ExpectBound 1, 1, 60.0#
4576             ExpectBound 2, 1, 2.0#
4577             ExpectSheet "bend_radius", 1.0#
4578             ExpectSheet "k_factor", 0.44#
4579             ExpectSheet "thickness", 2.0#
        Case 97
4581             ExpectVolume 792.06#
4582             ExpectBound 0, -1, -11.0#
4583             ExpectBound 1, -1, -0.997#
4584             ExpectBound 2, -1, -11.0#
4585             ExpectBound 0, 1, 11.0#
4586             ExpectBound 1, 1, 20.997#
4587             ExpectBound 2, 1, 11.0#
        Case 98
4589             ExpectVolume 792.06#
4590             ExpectBound 0, -1, -11.0#
4591             ExpectBound 1, -1, -20.997#
4592             ExpectBound 2, -1, -11.0#
4593             ExpectBound 0, 1, 11.0#
4594             ExpectBound 1, 1, 0.997#
4595             ExpectBound 2, 1, 11.0#
        Case 99
4597             ExpectVolume 792.06#
4598             ExpectBound 0, -1, -11.0#
4599             ExpectBound 1, -1, -0.997#
4600             ExpectBound 2, -1, -11.0#
4601             ExpectBound 0, 1, 11.0#
4602             ExpectBound 1, 1, 20.997#
4603             ExpectBound 2, 1, 11.0#
        Case 100
4605             ExpectVolume 792.06#
4606             ExpectBound 0, -1, -11.0#
4607             ExpectBound 1, -1, -0.997#
4608             ExpectBound 2, -1, -11.0#
4609             ExpectBound 0, 1, 11.0#
4610             ExpectBound 1, 1, 20.997#
4611             ExpectBound 2, 1, 11.0#
        Case 101
4613             ExpectVolume 792.06#
4614             ExpectBound 0, -1, -11.0#
4615             ExpectBound 1, -1, -0.997#
4616             ExpectBound 2, -1, -11.0#
4617             ExpectBound 0, 1, 11.0#
4618             ExpectBound 1, 1, 20.997#
4619             ExpectBound 2, 1, 11.0#
        Case 102
4621             ExpectVolume 1580.51#
4622             ExpectBound 1, -1, -1.0#
4623             ExpectBound 1, 1, 1.0#
4624             ExpectSize 0, 59.512#
4625             ExpectSize 1, 2.0#
4626             ExpectSize 2, 57.023#
        Case 103
4628             ExpectBound 1, -1, -0.997#
4629             ExpectBound 1, 1, 20.998#
4630             ExpectSize 0, 28.612#
4631             ExpectSize 1, 21.995#
4632             ExpectSize 2, 28.173#
        Case 104
4634             ExpectBound 0, -1, -11.0#
4635             ExpectBound 1, -1, -0.997#
4636             ExpectBound 2, -1, -11.0#
4637             ExpectBound 0, 1, 11.0#
4638             ExpectBound 2, 1, 11.0#
        Case 105
4640             ExpectVolume 9608.63#
4641             ExpectBound 0, -1, 0.0#
4642             ExpectBound 1, -1, 0.0#
4643             ExpectBound 2, -1, 0.0#
4644             ExpectBound 0, 1, 40.0#
4645             ExpectBound 1, 1, 30.0#
4646             ExpectBound 2, 1, 30.0#
    End Select
4648     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
4652     Select Case index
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
4677     Select Case index
        Case 49
4679             If number = 1 Then CandidateName = "getcorner-as-object"
4680             If number = 2 Then CandidateName = "collected-corners-readback"
4681             If number = 3 Then CandidateName = "no-readback"
        Case 50
4683             If number = 1 Then CandidateName = "getcorner-as-object"
4684             If number = 2 Then CandidateName = "collected-corners-readback"
4685             If number = 3 Then CandidateName = "no-readback"
        Case 51
4687             If number = 1 Then CandidateName = "getcorner-as-object"
4688             If number = 2 Then CandidateName = "collected-corners-readback"
4689             If number = 3 Then CandidateName = "no-readback"
        Case 52
4691             If number = 1 Then CandidateName = "getcorner-as-object"
4692             If number = 2 Then CandidateName = "collected-corners-readback"
4693             If number = 3 Then CandidateName = "no-readback"
        Case 53
4695             If number = 1 Then CandidateName = "getcorner-as-object"
4696             If number = 2 Then CandidateName = "collected-corners-readback"
4697             If number = 3 Then CandidateName = "no-readback"
        Case 54
4699             If number = 1 Then CandidateName = "getcorner-as-object"
4700             If number = 2 Then CandidateName = "collected-corners-readback"
4701             If number = 3 Then CandidateName = "no-readback"
        Case 55
4703             If number = 1 Then CandidateName = "reverse-false"
4704             If number = 2 Then CandidateName = "reverse-true"
4705             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4706             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
4708             If number = 1 Then CandidateName = "reverse-false"
4709             If number = 2 Then CandidateName = "reverse-true"
4710             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4711             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
4713             If number = 1 Then CandidateName = "reverse-false"
4714             If number = 2 Then CandidateName = "reverse-true"
4715             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4716             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
4718             If number = 1 Then CandidateName = "reverse-false"
4719             If number = 2 Then CandidateName = "reverse-true"
4720             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4721             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
4723             If number = 1 Then CandidateName = "getcorner-as-object"
4724             If number = 2 Then CandidateName = "collected-corners-readback"
4725             If number = 3 Then CandidateName = "no-readback"
        Case 86
4727             If number = 1 Then CandidateName = "edge-distance-align1"
4728             If number = 2 Then CandidateName = "edge-distance-align2"
4729             If number = 3 Then CandidateName = "face-distance-align1"
4730             If number = 4 Then CandidateName = "face-distance-align2"
4731             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
4733             If number = 1 Then CandidateName = "curve-start-vertex"
4734             If number = 2 Then CandidateName = "origin-on-curve"
4735             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 98
4737             If number = 1 Then CandidateName = "curve-start-vertex"
4738             If number = 2 Then CandidateName = "origin-on-curve"
4739             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 99
4741             If number = 1 Then CandidateName = "curve-start-vertex"
4742             If number = 2 Then CandidateName = "origin-on-curve"
4743             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 100
4745             If number = 1 Then CandidateName = "curve-start-vertex"
4746             If number = 2 Then CandidateName = "origin-on-curve"
4747             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 101
4749             If number = 1 Then CandidateName = "curve-start-vertex"
4750             If number = 2 Then CandidateName = "origin-on-curve"
4751             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 102
4753             If number = 1 Then CandidateName = "curve-start-vertex"
4754             If number = 2 Then CandidateName = "origin-on-curve"
4755             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 103
4757             If number = 1 Then CandidateName = "curve-start-vertex"
4758             If number = 2 Then CandidateName = "origin-on-curve"
4759             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 104
4761             If number = 1 Then CandidateName = "height-pitch-cumulative-height"
4762             If number = 2 Then CandidateName = "revolution-pitch-revolutions"
4763             If number = 3 Then CandidateName = "height-pitch-sketch-by-name"
4764             If number = 4 Then CandidateName = "revolution-pitch-sketch-by-name"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
4769     Select Case index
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
4881     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4885     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4891     Select Case index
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
4967             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4968             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
4970             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4971             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
4973             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4974             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
4976             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4977             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
4979             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4980             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
4982             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4983             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
4985             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4986             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
4988             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4989             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
4991             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4992             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
4994             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4995             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
4997             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4998             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5000             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5001             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5003             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5004             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5006             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5007             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5009             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5010             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5012             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5013             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5015             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5016             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5018             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5019             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5021             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5022             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5024             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5025             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5027             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5028             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5030             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5031             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5033             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5034             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5045             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5050     Select Case index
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
5083     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5084     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5086     doc.ClearSelection2 True
5087     StartSketch "XY", Nothing, 0.0#
5088     p = LocalPoint(0.0#, 0.0#, 0.0#)
5089     q = p
5090     p(0) = p(0) - 0.01#
5091     p(1) = p(1) - 0.015#
5092     q(0) = q(0) + 0.01#
5093     q(1) = q(1) + 0.015#
5094     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5095     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5097     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5098     EndEntity
5099     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5100     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5101     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5103     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5105     doc.SketchManager.InsertSketch True
5106     Set feature = NewestFeature()
5107     Remember "0", feature
5108     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5109     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5111     doc.ClearSelection2 True
5112     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5114     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5116     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5117     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5125     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5128     doc.ClearSelection2 True
5129     StartSketch "XY", Nothing, 0.0#
5130     p = LocalPoint(0.0#, 0.0#, 0.0#)
5131     q = p
5132     p(0) = p(0) - 0.01#
5133     p(1) = p(1) - 0.015#
5134     q(0) = q(0) + 0.01#
5135     q(1) = q(1) + 0.015#
5136     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5137     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5139     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5140     EndEntity
5141     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5142     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5143     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5145     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5147     doc.SketchManager.InsertSketch True
5148     Set feature = NewestFeature()
5149     Remember "0", feature
5150     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5153     doc.ClearSelection2 True
5154     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5156     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5158     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5159     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5168     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5171     doc.ClearSelection2 True
5172     StartSketch "XZ", Nothing, 0.0#
5173     p = LocalPoint(0.02#, 0.0#, 0.0#)
5174     q = LocalPoint(0.03#, 0.0#, 0.04#)
5175     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5176     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5178     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5179     EndEntity
5180     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5181     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5182     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5184     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5186     doc.SketchManager.InsertSketch True
5187     Set feature = NewestFeature()
5188     Remember "0", feature
5189     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5192     doc.ClearSelection2 True
5193     Set feature = Ref("last")
5194     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5196     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5198     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5200     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5202     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5203     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5212     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5213     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5215     doc.ClearSelection2 True
5216     StartSketch "XZ", Nothing, 0.0#
5217     p = LocalPoint(0.02#, 0.0#, 0.0#)
5218     q = LocalPoint(0.03#, 0.0#, 0.04#)
5219     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5220     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5222     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5223     EndEntity
5224     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5225     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5226     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5228     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5230     doc.SketchManager.InsertSketch True
5231     Set feature = NewestFeature()
5232     Remember "0", feature
5233     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5236     doc.ClearSelection2 True
5237     Set feature = Ref("last")
5238     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5240     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5242     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5244     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5246     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5247     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5256     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5259     doc.ClearSelection2 True
5260     StartSketch "XY", Nothing, 0.0#
5261     p = LocalPoint(0.0#, 0.0#, 0.0#)
5262     q = p
5263     p(0) = p(0) - 0.01#
5264     p(1) = p(1) - 0.015#
5265     q(0) = q(0) + 0.01#
5266     q(1) = q(1) + 0.015#
5267     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5268     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5270     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5271     EndEntity
5272     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5273     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5274     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5276     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5278     doc.SketchManager.InsertSketch True
5279     Set feature = NewestFeature()
5280     Remember "0", feature
5281     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5284     doc.ClearSelection2 True
5285     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5287     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5289     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5290     Remember "1", feature
5291     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5292     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5294     doc.ClearSelection2 True
5295     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5296     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5298     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5299     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5308     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5311     doc.ClearSelection2 True
5312     StartSketch "XY", Nothing, 0.0#
5313     p = LocalPoint(0.0#, 0.0#, 0.0#)
5314     q = p
5315     p(0) = p(0) - 0.01#
5316     p(1) = p(1) - 0.015#
5317     q(0) = q(0) + 0.01#
5318     q(1) = q(1) + 0.015#
5319     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5320     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5322     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5323     EndEntity
5324     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5325     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5326     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5328     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5330     doc.SketchManager.InsertSketch True
5331     Set feature = NewestFeature()
5332     Remember "0", feature
5333     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5334     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5336     doc.ClearSelection2 True
5337     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5339     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5341     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5342     Remember "1", feature
5343     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5344     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5346     doc.ClearSelection2 True
5347     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5348     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5350     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5351     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5359     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5362     doc.ClearSelection2 True
5363     StartSketch "XY", Nothing, 0.0#
5364     p = LocalPoint(0.0#, 0.0#, 0.0#)
5365     q = p
5366     p(0) = p(0) - 0.01#
5367     p(1) = p(1) - 0.015#
5368     q(0) = q(0) + 0.01#
5369     q(1) = q(1) + 0.015#
5370     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5371     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5373     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5374     EndEntity
5375     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5376     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5377     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5379     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5381     doc.SketchManager.InsertSketch True
5382     Set feature = NewestFeature()
5383     Remember "0", feature
5384     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5385     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5387     doc.ClearSelection2 True
5388     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5390     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5392     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5393     Remember "1", feature
5394     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5397     doc.ClearSelection2 True
5398     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5400     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5401     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5402     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5410     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5411     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5413     doc.ClearSelection2 True
5414     StartSketch "XY", Nothing, 0.0#
5415     p = LocalPoint(0.0#, 0.0#, 0.0#)
5416     q = p
5417     p(0) = p(0) - 0.01#
5418     p(1) = p(1) - 0.015#
5419     q(0) = q(0) + 0.01#
5420     q(1) = q(1) + 0.015#
5421     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5422     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5424     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5425     EndEntity
5426     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5427     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5428     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5430     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5432     doc.SketchManager.InsertSketch True
5433     Set feature = NewestFeature()
5434     Remember "0", feature
5435     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5438     doc.ClearSelection2 True
5439     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5441     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5443     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5444     Remember "1", feature
5445     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5448     doc.ClearSelection2 True
5449     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5451     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5452     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5453     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5461     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5464     doc.ClearSelection2 True
5465     StartSketch "XY", Nothing, 0.0#
5466     p = LocalPoint(0.0#, 0.0#, 0.0#)
5467     q = p
5468     p(0) = p(0) - 0.01#
5469     p(1) = p(1) - 0.015#
5470     q(0) = q(0) + 0.01#
5471     q(1) = q(1) + 0.015#
5472     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5473     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5475     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5476     EndEntity
5477     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5478     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5479     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5481     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5483     doc.SketchManager.InsertSketch True
5484     Set feature = NewestFeature()
5485     Remember "0", feature
5486     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5487     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5489     doc.ClearSelection2 True
5490     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5492     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5494     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5495     Remember "1", feature
5496     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5499     doc.ClearSelection2 True
5500     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5501     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5503     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5504     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5505     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5515     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5518     doc.ClearSelection2 True
5519     StartSketch "XY", Nothing, 0.0#
5520     p = LocalPoint(0.0#, 0.0#, 0.0#)
5521     q = p
5522     p(0) = p(0) - 0.01#
5523     p(1) = p(1) - 0.015#
5524     q(0) = q(0) + 0.01#
5525     q(1) = q(1) + 0.015#
5526     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5527     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5529     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5530     EndEntity
5531     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5532     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5533     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5535     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5537     doc.SketchManager.InsertSketch True
5538     Set feature = NewestFeature()
5539     Remember "0", feature
5540     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5543     doc.ClearSelection2 True
5544     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5546     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5548     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5549     Remember "1", feature
5550     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5553     doc.ClearSelection2 True
5554     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5555     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5556     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5557     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5559     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5560     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5561     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5562     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5563     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5573     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5576     doc.ClearSelection2 True
5577     StartSketch "XY", Nothing, 0.0#
5578     p = LocalPoint(0.0#, 0.0#, 0.0#)
5579     q = p
5580     p(0) = p(0) - 0.01#
5581     p(1) = p(1) - 0.015#
5582     q(0) = q(0) + 0.01#
5583     q(1) = q(1) + 0.015#
5584     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5585     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5587     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5588     EndEntity
5589     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5590     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5591     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5593     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5595     doc.SketchManager.InsertSketch True
5596     Set feature = NewestFeature()
5597     Remember "0", feature
5598     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5601     doc.ClearSelection2 True
5602     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5604     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5606     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5607     Remember "1", feature
5608     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5609     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5611     doc.ClearSelection2 True
5612     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5613     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5614     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5615     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5617     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5618     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5619     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5620     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5621     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5629     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5632     doc.ClearSelection2 True
5633     StartSketch "XY", Nothing, 0.0#
5634     p = LocalPoint(0.0#, 0.0#, 0.0#)
5635     q = p
5636     p(0) = p(0) - 0.01#
5637     p(1) = p(1) - 0.015#
5638     q(0) = q(0) + 0.01#
5639     q(1) = q(1) + 0.015#
5640     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5641     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5643     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5644     EndEntity
5645     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5646     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5647     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5649     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5651     doc.SketchManager.InsertSketch True
5652     Set feature = NewestFeature()
5653     Remember "0", feature
5654     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5657     doc.ClearSelection2 True
5658     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5660     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5662     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5663     Remember "1", feature
5664     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5667     doc.ClearSelection2 True
5668     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5670     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5671     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5672     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5680     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5683     doc.ClearSelection2 True
5684     StartSketch "XY", Nothing, 0.0#
5685     p = LocalPoint(0.0#, 0.0#, 0.0#)
5686     q = p
5687     p(0) = p(0) - 0.01#
5688     p(1) = p(1) - 0.015#
5689     q(0) = q(0) + 0.01#
5690     q(1) = q(1) + 0.015#
5691     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5692     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5694     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5695     EndEntity
5696     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5697     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5698     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5700     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5702     doc.SketchManager.InsertSketch True
5703     Set feature = NewestFeature()
5704     Remember "0", feature
5705     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5708     doc.ClearSelection2 True
5709     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5711     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5713     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5714     Remember "1", feature
5715     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5718     doc.ClearSelection2 True
5719     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5721     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5722     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5723     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5731     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5734     doc.ClearSelection2 True
5735     StartSketch "XY", Nothing, 0.0#
5736     p = LocalPoint(0.0#, 0.0#, 0.0#)
5737     q = p
5738     p(0) = p(0) - 0.01#
5739     p(1) = p(1) - 0.015#
5740     q(0) = q(0) + 0.01#
5741     q(1) = q(1) + 0.015#
5742     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5743     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5745     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5746     EndEntity
5747     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5748     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5749     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5751     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5753     doc.SketchManager.InsertSketch True
5754     Set feature = NewestFeature()
5755     Remember "0", feature
5756     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5759     doc.ClearSelection2 True
5760     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5762     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5764     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5765     Remember "1", feature
5766     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5769     doc.ClearSelection2 True
5770     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5771     If swMajor >= 34 Then
5772         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5774         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5777         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5779     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5780     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5788     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5791     doc.ClearSelection2 True
5792     StartSketch "XY", Nothing, 0.0#
5793     p = LocalPoint(0.0#, 0.0#, 0.0#)
5794     q = p
5795     p(0) = p(0) - 0.01#
5796     p(1) = p(1) - 0.015#
5797     q(0) = q(0) + 0.01#
5798     q(1) = q(1) + 0.015#
5799     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5800     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5802     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5803     EndEntity
5804     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5805     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5806     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5808     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5810     doc.SketchManager.InsertSketch True
5811     Set feature = NewestFeature()
5812     Remember "0", feature
5813     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5816     doc.ClearSelection2 True
5817     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5819     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5821     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5822     Remember "1", feature
5823     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5826     doc.ClearSelection2 True
5827     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5828     If swMajor >= 34 Then
5829         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5831         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5834         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5836     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5837     Remember "2", feature
End Sub

Private Sub Build15()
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
5880     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5881     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5883     doc.ClearSelection2 True
5884     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5885     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5886     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5894     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5895     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5897     doc.ClearSelection2 True
5898     StartSketch "XY", Nothing, 0.0#
5899     p = LocalPoint(0.0#, 0.0#, 0.0#)
5900     q = p
5901     p(0) = p(0) - 0.01#
5902     p(1) = p(1) - 0.015#
5903     q(0) = q(0) + 0.01#
5904     q(1) = q(1) + 0.015#
5905     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5906     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5908     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5909     EndEntity
5910     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5911     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5912     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5914     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5916     doc.SketchManager.InsertSketch True
5917     Set feature = NewestFeature()
5918     Remember "0", feature
5919     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5922     doc.ClearSelection2 True
5923     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5925     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5927     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5928     Remember "1", feature
5929     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5930     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5932     doc.ClearSelection2 True
5933     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5934     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5935     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
5978     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
5979     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5981     doc.ClearSelection2 True
5982     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5984     doc.InsertFeatureShell 0.0015#, False
5985     Set feature = NewestFeature()
5986     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5988     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5989     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5997     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5998     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6000     doc.ClearSelection2 True
6001     StartSketch "XY", Nothing, 0.0#
6002     p = LocalPoint(0.0#, 0.0#, 0.0#)
6003     q = p
6004     p(0) = p(0) - 0.01#
6005     p(1) = p(1) - 0.015#
6006     q(0) = q(0) + 0.01#
6007     q(1) = q(1) + 0.015#
6008     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6009     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6011     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6012     EndEntity
6013     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6014     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6015     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6017     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6019     doc.SketchManager.InsertSketch True
6020     Set feature = NewestFeature()
6021     Remember "0", feature
6022     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6023     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6025     doc.ClearSelection2 True
6026     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6028     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6030     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6031     Remember "1", feature
6032     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6035     doc.ClearSelection2 True
6036     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6038     doc.InsertFeatureShell 0.002#, False
6039     Set feature = NewestFeature()
6040     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6042     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6043     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6054     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6055     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6057     doc.ClearSelection2 True
6058     StartSketch "XY", Nothing, 0.0#
6059     p = LocalPoint(0.0#, 0.0#, 0.0#)
6060     q = LocalPoint(0.06#, 0.04#, 0.0#)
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
6075     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6076     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6078     doc.ClearSelection2 True
6079     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6081     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6083     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6084     Remember "1", feature
6085     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6086     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6088     doc.ClearSelection2 True
6089     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6090     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6092     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6093     Remember "hole", feature
6094     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6097     doc.ClearSelection2 True
6098     Set axis1 = WorldAxis(1, 0, 0)
6099     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6101     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6103     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6105     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6106     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6108     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6110     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6111     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6122     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6125     doc.ClearSelection2 True
6126     StartSketch "XY", Nothing, 0.0#
6127     p = LocalPoint(0.0#, 0.0#, 0.0#)
6128     q = LocalPoint(0.06#, 0.04#, 0.0#)
6129     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6130     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6132     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6133     EndEntity
6134     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6135     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6136     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6138     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6140     doc.SketchManager.InsertSketch True
6141     Set feature = NewestFeature()
6142     Remember "0", feature
6143     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6146     doc.ClearSelection2 True
6147     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6149     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6151     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6152     Remember "1", feature
6153     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6156     doc.ClearSelection2 True
6157     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6158     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6160     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6161     Remember "hole", feature
6162     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6163     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6165     doc.ClearSelection2 True
6166     Set axis1 = WorldAxis(1, 0, 0)
6167     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6169     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6171     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6173     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6174     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6176     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6178     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6179     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6188     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6191     doc.ClearSelection2 True
6192     StartSketch "XY", Nothing, 0.0#
6193     p = LocalPoint(0.0#, 0.0#, 0.0#)
6194     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6195     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6197     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6198     EndEntity
6199     Require segment, "Sketch entity creation failed"
6200     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6202     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6204     doc.SketchManager.InsertSketch True
6205     Set feature = NewestFeature()
6206     Remember "0", feature
6207     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6208     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6210     doc.ClearSelection2 True
6211     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6213     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6215     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6216     Remember "1", feature
6217     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6220     doc.ClearSelection2 True
6221     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6222     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6224     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6225     Remember "hole", feature
6226     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6229     doc.ClearSelection2 True
6230     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6232     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6234     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6235     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6237     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6239     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6240     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6249     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6250     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6252     doc.ClearSelection2 True
6253     StartSketch "XY", Nothing, 0.0#
6254     p = LocalPoint(0.0#, 0.0#, 0.0#)
6255     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6256     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6258     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6259     EndEntity
6260     Require segment, "Sketch entity creation failed"
6261     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6263     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6265     doc.SketchManager.InsertSketch True
6266     Set feature = NewestFeature()
6267     Remember "0", feature
6268     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6271     doc.ClearSelection2 True
6272     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6274     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6276     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6277     Remember "1", feature
6278     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6281     doc.ClearSelection2 True
6282     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6283     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6285     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6286     Remember "hole", feature
6287     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6290     doc.ClearSelection2 True
6291     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6293     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6295     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6296     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6298     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6300     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6301     Remember "3", feature
End Sub

Private Sub Build23()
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
6344     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6347     doc.ClearSelection2 True
6348     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6349     p = LocalPoint(0.0#, 0.015#, 0.005#)
6350     q = p
6351     p(0) = p(0) - 0.0025#
6352     p(1) = p(1) - 0.0025#
6353     q(0) = q(0) + 0.0025#
6354     q(1) = q(1) + 0.0025#
6355     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6356     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6358     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6359     EndEntity
6360     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6361     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6362     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6364     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6366     doc.SketchManager.InsertSketch True
6367     Set feature = NewestFeature()
6368     Remember "boss_profile", feature
6369     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6370     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6372     doc.ClearSelection2 True
6373     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6375     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6377     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6378     Remember "boss", feature
6379     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6382     doc.ClearSelection2 True
6383     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6385     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6387     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6388     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6390     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6392     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6393     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6401     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6404     doc.ClearSelection2 True
6405     StartSketch "XY", Nothing, 0.0#
6406     p = LocalPoint(0.0#, 0.0#, 0.0#)
6407     q = p
6408     p(0) = p(0) - 0.01#
6409     p(1) = p(1) - 0.015#
6410     q(0) = q(0) + 0.01#
6411     q(1) = q(1) + 0.015#
6412     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6413     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6415     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6416     EndEntity
6417     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6418     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6419     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6421     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6423     doc.SketchManager.InsertSketch True
6424     Set feature = NewestFeature()
6425     Remember "0", feature
6426     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6429     doc.ClearSelection2 True
6430     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6432     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6434     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6435     Remember "1", feature
6436     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6439     doc.ClearSelection2 True
6440     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6441     p = LocalPoint(0.0#, 0.015#, 0.005#)
6442     q = p
6443     p(0) = p(0) - 0.003#
6444     p(1) = p(1) - 0.0025#
6445     q(0) = q(0) + 0.003#
6446     q(1) = q(1) + 0.0025#
6447     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6448     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6450     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6451     EndEntity
6452     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6453     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6454     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6456     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6458     doc.SketchManager.InsertSketch True
6459     Set feature = NewestFeature()
6460     Remember "boss_profile", feature
6461     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6464     doc.ClearSelection2 True
6465     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6467     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6469     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6470     Remember "boss", feature
6471     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6474     doc.ClearSelection2 True
6475     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6477     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6479     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6480     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6482     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6484     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6485     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6494     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6497     doc.ClearSelection2 True
6498     StartSketch "XY", Nothing, 0.0#
6499     p = LocalPoint(0.0#, 0.0#, 0.0#)
6500     q = LocalPoint(0.03#, 0.0#, 0.0#)
6501     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6502     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6504     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6505     EndEntity
6506     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6508     segment.ConstructionGeometry = False
6509     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6510     p = LocalPoint(0.03#, 0.0#, 0.0#)
6511     q = LocalPoint(0.04#, 0.01#, 0.0#)
6512     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6513     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6514     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6516     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6517     EndEntity
6518     Require segment, "Sketch entity creation failed"
6519     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6520     p = LocalPoint(0.04#, 0.01#, 0.0#)
6521     q = LocalPoint(0.04#, 0.03#, 0.0#)
6522     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6523     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6525     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6526     EndEntity
6527     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6529     segment.ConstructionGeometry = False
6530     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6532     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6534     doc.SketchManager.InsertSketch True
6535     Set feature = NewestFeature()
6536     Remember "path", feature
6537     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6538     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6540     doc.ClearSelection2 True
6541     StartSketch "YZ", Nothing, 0.0#
6542     p = LocalPoint(0.0#, 0.0#, 0.0#)
6543     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6544     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6546     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6547     EndEntity
6548     Require segment, "Sketch entity creation failed"
6549     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6551     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6553     doc.SketchManager.InsertSketch True
6554     Set feature = NewestFeature()
6555     Remember "profile", feature
6556     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6559     doc.ClearSelection2 True
6560     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6562     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6563     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6565     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6567     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6568     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6577     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6580     doc.ClearSelection2 True
6581     StartSketch "XY", Nothing, 0.0#
6582     p = LocalPoint(0.0#, 0.0#, 0.0#)
6583     q = LocalPoint(0.03#, 0.0#, 0.0#)
6584     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6585     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6587     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6588     EndEntity
6589     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6591     segment.ConstructionGeometry = False
6592     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6593     p = LocalPoint(0.03#, 0.0#, 0.0#)
6594     q = LocalPoint(0.04#, 0.01#, 0.0#)
6595     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6596     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6597     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6599     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6600     EndEntity
6601     Require segment, "Sketch entity creation failed"
6602     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6603     p = LocalPoint(0.04#, 0.01#, 0.0#)
6604     q = LocalPoint(0.04#, 0.03#, 0.0#)
6605     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6606     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6608     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6609     EndEntity
6610     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6612     segment.ConstructionGeometry = False
6613     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6615     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6617     doc.SketchManager.InsertSketch True
6618     Set feature = NewestFeature()
6619     Remember "path", feature
6620     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6623     doc.ClearSelection2 True
6624     StartSketch "YZ", Nothing, 0.0#
6625     p = LocalPoint(0.0#, 0.0#, 0.0#)
6626     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6627     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6629     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6630     EndEntity
6631     Require segment, "Sketch entity creation failed"
6632     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6634     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6636     doc.SketchManager.InsertSketch True
6637     Set feature = NewestFeature()
6638     Remember "profile", feature
6639     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6640     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6642     doc.ClearSelection2 True
6643     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6645     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6646     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6648     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6650     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6651     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6660     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6663     doc.ClearSelection2 True
6664     StartSketch "XY", Nothing, 0.0#
6665     p = LocalPoint(0.0#, 0.0#, 0.0#)
6666     q = p
6667     p(0) = p(0) - 0.01#
6668     p(1) = p(1) - 0.01#
6669     q(0) = q(0) + 0.01#
6670     q(1) = q(1) + 0.01#
6671     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6672     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6674     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6675     EndEntity
6676     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6677     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6678     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6680     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6682     doc.SketchManager.InsertSketch True
6683     Set feature = NewestFeature()
6684     Remember "bottom", feature
6685     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6688     doc.ClearSelection2 True
6689     StartSketch "XY", Nothing, 0.03#
6690     p = LocalPoint(0.0#, 0.0#, 0.03#)
6691     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6692     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6694     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6695     EndEntity
6696     Require segment, "Sketch entity creation failed"
6697     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6699     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6701     doc.SketchManager.InsertSketch True
6702     Set feature = NewestFeature()
6703     Remember "top", feature
6704     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6707     doc.ClearSelection2 True
6708     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6710     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6711     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6713     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6715     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6716     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6725     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6728     doc.ClearSelection2 True
6729     StartSketch "XY", Nothing, 0.0#
6730     p = LocalPoint(0.0#, 0.0#, 0.0#)
6731     q = p
6732     p(0) = p(0) - 0.01#
6733     p(1) = p(1) - 0.01#
6734     q(0) = q(0) + 0.01#
6735     q(1) = q(1) + 0.01#
6736     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6737     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6739     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6740     EndEntity
6741     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6742     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6743     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6745     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6747     doc.SketchManager.InsertSketch True
6748     Set feature = NewestFeature()
6749     Remember "bottom", feature
6750     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6753     doc.ClearSelection2 True
6754     StartSketch "XY", Nothing, 0.04#
6755     p = LocalPoint(0.0#, 0.0#, 0.04#)
6756     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6757     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6759     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6760     EndEntity
6761     Require segment, "Sketch entity creation failed"
6762     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6764     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6766     doc.SketchManager.InsertSketch True
6767     Set feature = NewestFeature()
6768     Remember "top", feature
6769     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6772     doc.ClearSelection2 True
6773     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6775     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6776     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6778     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6780     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6781     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6790     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6791     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6793     doc.ClearSelection2 True
6794     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6796     Set feature = doc.FirstFeature()
6797     Remember "0", feature
6798     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6801     doc.ClearSelection2 True
6802     StartSketch "XY", Nothing, 0.0#
6803     p = LocalPoint(0.0#, 0.0#, 0.0#)
6804     q = p
6805     p(0) = p(0) - 0.01#
6806     p(1) = p(1) - 0.015#
6807     q(0) = q(0) + 0.01#
6808     q(1) = q(1) + 0.015#
6809     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6810     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6812     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6813     EndEntity
6814     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6815     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6816     Set widthDimension = lastDimension
6817     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6819     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6821     doc.SketchManager.InsertSketch True
6822     Set feature = NewestFeature()
6823     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6824     Set widthDimension = Nothing
6825     Remember "1", feature
6826     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6827     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6829     doc.ClearSelection2 True
6830     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6832     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6834     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6835     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6837     Set display = feature.GetFirstDisplayDimension()
6838     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6840     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6841     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6850     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6853     doc.ClearSelection2 True
6854     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6856     Set feature = doc.FirstFeature()
6857     Remember "0", feature
6858     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6861     doc.ClearSelection2 True
6862     StartSketch "XY", Nothing, 0.0#
6863     p = LocalPoint(0.0#, 0.0#, 0.0#)
6864     q = p
6865     p(0) = p(0) - 0.0125#
6866     p(1) = p(1) - 0.015#
6867     q(0) = q(0) + 0.0125#
6868     q(1) = q(1) + 0.015#
6869     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6870     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6872     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6873     EndEntity
6874     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6875     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6876     Set widthDimension = lastDimension
6877     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6879     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6881     doc.SketchManager.InsertSketch True
6882     Set feature = NewestFeature()
6883     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6884     Set widthDimension = Nothing
6885     Remember "1", feature
6886     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6887     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6889     doc.ClearSelection2 True
6890     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6892     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6894     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6895     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6897     Set display = feature.GetFirstDisplayDimension()
6898     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6900     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6901     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6908     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6909     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6911     doc.ClearSelection2 True
6912     StartSketch "XY", Nothing, 0.015#
6913     p = LocalPoint(0.0#, 0.0#, 0.015#)
6914     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6915     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6917     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6918     EndEntity
6919     Require segment, "Sketch entity creation failed"
6920     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6922     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6924     doc.SketchManager.InsertSketch True
6925     Set feature = NewestFeature()
6926     Remember "0", feature
6927     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6930     doc.ClearSelection2 True
6931     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6933     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6935     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6936     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6943     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6944     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6946     doc.ClearSelection2 True
6947     StartSketch "XY", Nothing, 0.02#
6948     p = LocalPoint(0.0#, 0.0#, 0.02#)
6949     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6950     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6952     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6953     EndEntity
6954     Require segment, "Sketch entity creation failed"
6955     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6957     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6959     doc.SketchManager.InsertSketch True
6960     Set feature = NewestFeature()
6961     Remember "0", feature
6962     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6965     doc.ClearSelection2 True
6966     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6968     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6970     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6971     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6979     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6982     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6984     doc.SketchManager.Insert3DSketch True
6985     p = Array(0.0#, 0.0#, 0.0#)
6986     q = Array(0.02#, 0.0#, 0.0#)
6987     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6988     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6990     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6991     EndEntity
6992     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6994     segment.ConstructionGeometry = False
6995     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6996     p = Array(0.02#, 0.0#, 0.0#)
6997     q = Array(0.02#, 0.02#, 0.01#)
6998     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6999     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7001     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7002     EndEntity
7003     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7005     segment.ConstructionGeometry = False
7006     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7008     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7010     doc.SketchManager.Insert3DSketch True
7011     Set feature = NewestFeature()
7012     Remember "path", feature
7013     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7014     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7016     doc.ClearSelection2 True
7017     StartSketch "YZ", Nothing, 0.0#
7018     p = LocalPoint(0.0#, 0.0#, 0.0#)
7019     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7020     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7022     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7023     EndEntity
7024     Require segment, "Sketch entity creation failed"
7025     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7027     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7029     doc.SketchManager.InsertSketch True
7030     Set feature = NewestFeature()
7031     Remember "profile", feature
7032     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7035     doc.ClearSelection2 True
7036     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7038     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7039     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7041     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7043     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7044     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7052     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7055     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7057     doc.SketchManager.Insert3DSketch True
7058     p = Array(0.0#, 0.0#, 0.0#)
7059     q = Array(0.02#, 0.0#, 0.0#)
7060     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7061     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7063     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7064     EndEntity
7065     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7067     segment.ConstructionGeometry = False
7068     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7069     p = Array(0.02#, 0.0#, 0.0#)
7070     q = Array(0.02#, 0.02#, 0.015#)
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
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7083     doc.SketchManager.Insert3DSketch True
7084     Set feature = NewestFeature()
7085     Remember "path", feature
7086     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7087     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7089     doc.ClearSelection2 True
7090     StartSketch "YZ", Nothing, 0.0#
7091     p = LocalPoint(0.0#, 0.0#, 0.0#)
7092     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7093     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7095     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7096     EndEntity
7097     Require segment, "Sketch entity creation failed"
7098     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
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

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7126     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7129     doc.ClearSelection2 True
7130     StartSketch "XY", Nothing, 0.0#
7131     p = LocalPoint(0.0#, 0.0#, 0.0#)
7132     q = p
7133     p(0) = p(0) - 0.01#
7134     p(1) = p(1) - 0.015#
7135     q(0) = q(0) + 0.01#
7136     q(1) = q(1) + 0.015#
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
7150     Remember "0", feature
7151     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7154     doc.ClearSelection2 True
7155     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7157     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7159     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7160     Remember "1", feature
7161     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7164     doc.ClearSelection2 True
7165     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7167     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7169     doc.GraphicsRedraw2
7170     Set feature = lastFeature
7171     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7180     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7183     doc.ClearSelection2 True
7184     StartSketch "XY", Nothing, 0.0#
7185     p = LocalPoint(0.0#, 0.0#, 0.0#)
7186     q = p
7187     p(0) = p(0) - 0.01#
7188     p(1) = p(1) - 0.015#
7189     q(0) = q(0) + 0.01#
7190     q(1) = q(1) + 0.015#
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
7205     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7208     doc.ClearSelection2 True
7209     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7211     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7213     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7214     Remember "1", feature
7215     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7218     doc.ClearSelection2 True
7219     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7221     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7223     doc.GraphicsRedraw2
7224     Set feature = lastFeature
7225     Remember "2", feature
7226     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7229     doc.ClearSelection2 True
7230     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7232     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7234     doc.GraphicsRedraw2
7235     Set feature = lastFeature
7236     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7243     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7246     doc.ClearSelection2 True
7247     StartSketch "XY", Nothing, 0.0#
7248     p = LocalPoint(0.0#, 0.0#, 0.0#)
7249     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7250     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7252     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7253     EndEntity
7254     Require segment, "Sketch entity creation failed"
7255     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7257     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7259     doc.SketchManager.InsertSketch True
7260     Set feature = NewestFeature()
7261     Remember "0", feature
7262     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7265     doc.ClearSelection2 True
7266     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7268     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7270     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7271     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7279     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7280     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7282     doc.ClearSelection2 True
7283     StartSketch "XY", Nothing, 0.0#
7284     p = LocalPoint(0.0#, 0.0#, 0.0#)
7285     q = LocalPoint(0.1#, 0.06#, 0.0#)
7286     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7287     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7289     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7290     EndEntity
7291     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7292     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7293     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7295     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7297     doc.SketchManager.InsertSketch True
7298     Set feature = NewestFeature()
7299     Remember "0", feature
7300     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7303     doc.ClearSelection2 True
7304     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7305     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7313     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7316     doc.ClearSelection2 True
7317     StartSketch "XY", Nothing, 0.0#
7318     p = LocalPoint(0.0#, 0.0#, 0.0#)
7319     q = LocalPoint(0.1#, 0.06#, 0.0#)
7320     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7321     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7323     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7324     EndEntity
7325     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7326     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7327     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7329     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7331     doc.SketchManager.InsertSketch True
7332     Set feature = NewestFeature()
7333     Remember "0", feature
7334     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7335     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7337     doc.ClearSelection2 True
7338     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7339     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7348     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7349     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7351     doc.ClearSelection2 True
7352     StartSketch "XY", Nothing, 0.0#
7353     p = LocalPoint(0.0#, 0.0#, 0.0#)
7354     q = LocalPoint(0.1#, 0.06#, 0.0#)
7355     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7356     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7358     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7359     EndEntity
7360     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7361     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7362     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7364     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7366     doc.SketchManager.InsertSketch True
7367     Set feature = NewestFeature()
7368     Remember "0", feature
7369     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7370     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7372     doc.ClearSelection2 True
7373     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7374     Remember "1", feature
7375     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7378     doc.ClearSelection2 True
7379     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7380     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7381     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7390     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7391     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7393     doc.ClearSelection2 True
7394     StartSketch "XY", Nothing, 0.0#
7395     p = LocalPoint(0.0#, 0.0#, 0.0#)
7396     q = LocalPoint(0.1#, 0.06#, 0.0#)
7397     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7398     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7400     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7401     EndEntity
7402     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7403     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7404     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7406     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7408     doc.SketchManager.InsertSketch True
7409     Set feature = NewestFeature()
7410     Remember "0", feature
7411     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7414     doc.ClearSelection2 True
7415     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7416     Remember "1", feature
7417     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7420     doc.ClearSelection2 True
7421     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7422     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7423     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7432     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7433     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7435     doc.ClearSelection2 True
7436     StartSketch "XY", Nothing, 0.0#
7437     p = LocalPoint(0.0#, 0.0#, 0.0#)
7438     q = LocalPoint(0.1#, 0.06#, 0.0#)
7439     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7440     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7442     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7443     EndEntity
7444     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7445     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7446     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7448     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7450     doc.SketchManager.InsertSketch True
7451     Set feature = NewestFeature()
7452     Remember "0", feature
7453     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7454     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7456     doc.ClearSelection2 True
7457     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7458     Remember "1", feature
7459     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7462     doc.ClearSelection2 True
7463     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7464     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7465     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7474     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7477     doc.ClearSelection2 True
7478     StartSketch "XY", Nothing, 0.0#
7479     p = LocalPoint(0.0#, 0.0#, 0.0#)
7480     q = LocalPoint(0.1#, 0.06#, 0.0#)
7481     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7482     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7484     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7485     EndEntity
7486     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7487     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7488     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7490     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7492     doc.SketchManager.InsertSketch True
7493     Set feature = NewestFeature()
7494     Remember "0", feature
7495     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7496     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7498     doc.ClearSelection2 True
7499     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7500     Remember "1", feature
7501     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7504     doc.ClearSelection2 True
7505     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7506     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7507     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7516     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7519     doc.ClearSelection2 True
7520     StartSketch "XY", Nothing, 0.0#
7521     p = LocalPoint(0.0#, 0.0#, 0.0#)
7522     q = LocalPoint(0.1#, 0.06#, 0.0#)
7523     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7524     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7526     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7527     EndEntity
7528     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7529     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7530     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7532     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7534     doc.SketchManager.InsertSketch True
7535     Set feature = NewestFeature()
7536     Remember "0", feature
7537     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7538     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7540     doc.ClearSelection2 True
7541     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7542     Remember "1", feature
7543     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7546     doc.ClearSelection2 True
7547     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7548     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7549     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7559     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7562     doc.ClearSelection2 True
7563     StartSketch "XY", Nothing, 0.0#
7564     p = LocalPoint(0.0#, 0.0#, 0.0#)
7565     q = LocalPoint(0.1#, 0.06#, 0.0#)
7566     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7567     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7569     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7570     EndEntity
7571     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7572     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7573     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7575     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7577     doc.SketchManager.InsertSketch True
7578     Set feature = NewestFeature()
7579     Remember "0", feature
7580     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7583     doc.ClearSelection2 True
7584     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7585     Remember "1", feature
7586     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7587     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7589     doc.ClearSelection2 True
7590     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7591     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7592     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7593     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7603     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7606     doc.ClearSelection2 True
7607     StartSketch "XY", Nothing, 0.0#
7608     p = LocalPoint(0.0#, 0.0#, 0.0#)
7609     q = LocalPoint(0.1#, 0.06#, 0.0#)
7610     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7611     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7613     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7614     EndEntity
7615     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7616     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7617     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7619     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7621     doc.SketchManager.InsertSketch True
7622     Set feature = NewestFeature()
7623     Remember "0", feature
7624     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7627     doc.ClearSelection2 True
7628     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7629     Remember "1", feature
7630     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7631     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7633     doc.ClearSelection2 True
7634     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7635     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7636     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7637     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7646     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7649     doc.ClearSelection2 True
7650     StartSketch "XY", Nothing, 0.0#
7651     p = LocalPoint(0.0#, 0.0#, 0.0#)
7652     q = LocalPoint(0.1#, 0.06#, 0.0#)
7653     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7654     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7656     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7657     EndEntity
7658     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7659     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7660     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7662     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7664     doc.SketchManager.InsertSketch True
7665     Set feature = NewestFeature()
7666     Remember "0", feature
7667     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7668     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7670     doc.ClearSelection2 True
7671     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7672     Remember "1", feature
7673     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7676     doc.ClearSelection2 True
7677     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7678     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7679     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7692     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7695     doc.ClearSelection2 True
7696     StartSketch "XY", Nothing, 0.0#
7697     p = LocalPoint(0.0#, 0.0#, 0.0#)
7698     q = LocalPoint(0.1#, 0.06#, 0.0#)
7699     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7700     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7702     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7703     EndEntity
7704     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7705     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7706     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7708     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7710     doc.SketchManager.InsertSketch True
7711     Set feature = NewestFeature()
7712     Remember "0", feature
7713     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7714     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7716     doc.ClearSelection2 True
7717     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7718     Remember "1", feature
7719     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7722     doc.ClearSelection2 True
7723     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7724     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7725     Set flangeEdges(0) = segment
7726     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7727     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7728     Set flangeEdges(1) = segment
7729     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7730     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7731     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7732     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7741     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7744     doc.ClearSelection2 True
7745     StartSketch "XY", Nothing, 0.0#
7746     p = LocalPoint(0.0#, 0.0#, 0.0#)
7747     q = LocalPoint(0.1#, 0.06#, 0.0#)
7748     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7749     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7751     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7752     EndEntity
7753     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7754     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7755     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7757     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7759     doc.SketchManager.InsertSketch True
7760     Set feature = NewestFeature()
7761     Remember "0", feature
7762     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7765     doc.ClearSelection2 True
7766     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7767     Remember "1", feature
7768     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7769     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7771     doc.ClearSelection2 True
7772     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7773     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7774     Set flangeEdges(0) = segment
7775     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7776     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7777     Set flangeEdges(1) = segment
7778     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7779     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7780     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7781     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7790     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7791     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7793     doc.ClearSelection2 True
7794     StartSketch "XY", Nothing, 0.0#
7795     p = LocalPoint(0.0#, 0.0#, 0.0#)
7796     q = LocalPoint(0.1#, 0.06#, 0.0#)
7797     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7798     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7800     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7801     EndEntity
7802     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7803     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7804     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7806     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7808     doc.SketchManager.InsertSketch True
7809     Set feature = NewestFeature()
7810     Remember "0", feature
7811     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7814     doc.ClearSelection2 True
7815     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7816     Remember "1", feature
7817     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7820     doc.ClearSelection2 True
7821     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7822     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7823     Set flangeEdges(0) = segment
7824     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7825     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7826     Set flangeEdges(1) = segment
7827     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7828     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7829     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7830     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7839     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7840     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7842     doc.ClearSelection2 True
7843     StartSketch "XY", Nothing, 0.0#
7844     p = LocalPoint(0.0#, 0.0#, 0.0#)
7845     q = LocalPoint(0.1#, 0.06#, 0.0#)
7846     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7847     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7849     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7850     EndEntity
7851     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7852     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7853     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7855     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7857     doc.SketchManager.InsertSketch True
7858     Set feature = NewestFeature()
7859     Remember "0", feature
7860     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7863     doc.ClearSelection2 True
7864     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7865     Remember "1", feature
7866     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7869     doc.ClearSelection2 True
7870     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7871     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7872     Set flangeEdges(0) = segment
7873     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7874     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7875     Set flangeEdges(1) = segment
7876     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7877     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7878     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7879     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7888     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7891     doc.ClearSelection2 True
7892     StartSketch "XY", Nothing, 0.0#
7893     p = LocalPoint(0.0#, 0.0#, 0.0#)
7894     q = LocalPoint(0.1#, 0.06#, 0.0#)
7895     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7896     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7898     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7899     EndEntity
7900     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7901     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7902     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7904     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7906     doc.SketchManager.InsertSketch True
7907     Set feature = NewestFeature()
7908     Remember "0", feature
7909     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7910     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7912     doc.ClearSelection2 True
7913     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7914     Remember "1", feature
7915     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7916     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7918     doc.ClearSelection2 True
7919     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7920     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7921     Set flangeEdges(0) = segment
7922     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7923     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7924     Set flangeEdges(1) = segment
7925     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7926     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7927     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7928     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7937     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7938     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7940     doc.ClearSelection2 True
7941     StartSketch "XY", Nothing, 0.0#
7942     p = LocalPoint(0.0#, 0.0#, 0.0#)
7943     q = LocalPoint(0.1#, 0.06#, 0.0#)
7944     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7945     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7947     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7948     EndEntity
7949     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7950     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7951     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7953     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7955     doc.SketchManager.InsertSketch True
7956     Set feature = NewestFeature()
7957     Remember "0", feature
7958     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7961     doc.ClearSelection2 True
7962     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7963     Remember "1", feature
7964     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7965     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7967     doc.ClearSelection2 True
7968     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7969     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7970     Set flangeEdges(0) = segment
7971     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7972     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7973     Set flangeEdges(1) = segment
7974     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7975     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
7976     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7977     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7986     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7989     doc.ClearSelection2 True
7990     StartSketch "XY", Nothing, 0.0#
7991     p = LocalPoint(0.0#, 0.0#, 0.0#)
7992     q = LocalPoint(0.1#, 0.06#, 0.0#)
7993     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7994     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7996     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7997     EndEntity
7998     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7999     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8000     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8002     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8004     doc.SketchManager.InsertSketch True
8005     Set feature = NewestFeature()
8006     Remember "0", feature
8007     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8010     doc.ClearSelection2 True
8011     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8012     Remember "1", feature
8013     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8014     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8016     doc.ClearSelection2 True
8017     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8018     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8019     Remember "2", feature
8020     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8023     doc.ClearSelection2 True
8024     p = Array(0.05#, 0.06#, 0.022#)
8025     p(2) = FlangeTop(p(2), 2, 1)
8026     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8027     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8036     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8039     doc.ClearSelection2 True
8040     StartSketch "XY", Nothing, 0.0#
8041     p = LocalPoint(0.0#, 0.0#, 0.0#)
8042     q = LocalPoint(0.1#, 0.06#, 0.0#)
8043     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8044     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8046     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8047     EndEntity
8048     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8049     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8050     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8052     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8054     doc.SketchManager.InsertSketch True
8055     Set feature = NewestFeature()
8056     Remember "0", feature
8057     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8060     doc.ClearSelection2 True
8061     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8062     Remember "1", feature
8063     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8066     doc.ClearSelection2 True
8067     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8068     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8069     Remember "2", feature
8070     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8071     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8073     doc.ClearSelection2 True
8074     p = Array(0.05#, 0.06#, 0.022#)
8075     p(2) = FlangeTop(p(2), 2, 1)
8076     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8077     Remember "3", feature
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
8098     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8101     doc.ClearSelection2 True
8102     StartSketch "XY", Nothing, 0.0#
8103     p = LocalPoint(0.0#, 0.0#, 0.0#)
8104     q = LocalPoint(0.1#, 0.06#, 0.0#)
8105     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8106     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8108     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8109     EndEntity
8110     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8111     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8112     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8114     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8116     doc.SketchManager.InsertSketch True
8117     Set feature = NewestFeature()
8118     Remember "0", feature
8119     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8122     doc.ClearSelection2 True
8123     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8124     Remember "1", feature
8125     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8128     doc.ClearSelection2 True
8129     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8130     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8131     Remember "2", feature
8132     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8133     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8135     doc.ClearSelection2 True
8136     p = Array(0.05#, 0.06#, 0.022#)
8137     p(2) = FlangeTop(p(2), 2, 1)
8138     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8139     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8148     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8151     doc.ClearSelection2 True
8152     StartSketch "XY", Nothing, 0.0#
8153     p = LocalPoint(0.0#, 0.0#, 0.0#)
8154     q = LocalPoint(0.1#, 0.06#, 0.0#)
8155     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8156     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8158     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8159     EndEntity
8160     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8161     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8162     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8164     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8166     doc.SketchManager.InsertSketch True
8167     Set feature = NewestFeature()
8168     Remember "0", feature
8169     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8172     doc.ClearSelection2 True
8173     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8174     Remember "1", feature
8175     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8178     doc.ClearSelection2 True
8179     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8180     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8181     Remember "2", feature
8182     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8185     doc.ClearSelection2 True
8186     p = Array(0.05#, 0.06#, 0.022#)
8187     p(2) = FlangeTop(p(2), 2, 1)
8188     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8189     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8198     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8201     doc.ClearSelection2 True
8202     StartSketch "XY", Nothing, 0.0#
8203     p = LocalPoint(0.0#, 0.0#, 0.0#)
8204     q = LocalPoint(0.1#, 0.06#, 0.0#)
8205     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8206     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8208     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8209     EndEntity
8210     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8211     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8212     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8214     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8216     doc.SketchManager.InsertSketch True
8217     Set feature = NewestFeature()
8218     Remember "0", feature
8219     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8220     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8222     doc.ClearSelection2 True
8223     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8224     Remember "1", feature
8225     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8228     doc.ClearSelection2 True
8229     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8230     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8231     Set flangeEdges(0) = segment
8232     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
8233     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8234     Set flangeEdges(1) = segment
8235     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
8236     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8237     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8238     Remember "2", feature
8239     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8242     doc.ClearSelection2 True
8243     Set feature = FoldedFlatPattern()
8244     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8253     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8256     doc.ClearSelection2 True
8257     StartSketch "XY", Nothing, 0.0#
8258     p = LocalPoint(0.0#, 0.0#, 0.0#)
8259     q = LocalPoint(0.1#, 0.06#, 0.0#)
8260     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8261     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8263     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8264     EndEntity
8265     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8266     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8267     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8269     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8271     doc.SketchManager.InsertSketch True
8272     Set feature = NewestFeature()
8273     Remember "0", feature
8274     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8277     doc.ClearSelection2 True
8278     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8279     Remember "1", feature
8280     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8281     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8283     doc.ClearSelection2 True
8284     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8285     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8286     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8295     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8296     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8298     doc.ClearSelection2 True
8299     StartSketch "XY", Nothing, 0.0#
8300     p = LocalPoint(0.0#, 0.0#, 0.0#)
8301     q = LocalPoint(0.1#, 0.06#, 0.0#)
8302     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8303     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8305     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8306     EndEntity
8307     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8308     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8309     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8311     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8313     doc.SketchManager.InsertSketch True
8314     Set feature = NewestFeature()
8315     Remember "0", feature
8316     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8319     doc.ClearSelection2 True
8320     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8321     Remember "1", feature
8322     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8325     doc.ClearSelection2 True
8326     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8327     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8328     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8337     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8340     doc.ClearSelection2 True
8341     StartSketch "XY", Nothing, 0.0#
8342     p = LocalPoint(0.0#, 0.0#, 0.0#)
8343     q = LocalPoint(0.1#, 0.06#, 0.0#)
8344     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8345     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8347     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8348     EndEntity
8349     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8350     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8351     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8353     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8355     doc.SketchManager.InsertSketch True
8356     Set feature = NewestFeature()
8357     Remember "0", feature
8358     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8361     doc.ClearSelection2 True
8362     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8363     Remember "1", feature
8364     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8365     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8367     doc.ClearSelection2 True
8368     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8369     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8370     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8379     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8382     doc.ClearSelection2 True
8383     StartSketch "XY", Nothing, 0.0#
8384     p = LocalPoint(0.0#, 0.0#, 0.0#)
8385     q = LocalPoint(0.1#, 0.06#, 0.0#)
8386     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8387     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8389     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8390     EndEntity
8391     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8392     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8393     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8395     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8397     doc.SketchManager.InsertSketch True
8398     Set feature = NewestFeature()
8399     Remember "0", feature
8400     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8403     doc.ClearSelection2 True
8404     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8405     Remember "1", feature
8406     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8409     doc.ClearSelection2 True
8410     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8411     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8412     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8420     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8421     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8423     doc.ClearSelection2 True
8424     StartSketch "XY", Nothing, 0.0#
8425     p = LocalPoint(0.0#, 0.0#, 0.0#)
8426     q = LocalPoint(0.1#, 0.06#, 0.0#)
8427     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8428     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8430     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8431     EndEntity
8432     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8433     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8434     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8436     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8438     doc.SketchManager.InsertSketch True
8439     Set feature = NewestFeature()
8440     Remember "0", feature
8441     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8442     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8444     doc.ClearSelection2 True
8445     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8446     Remember "1", feature
8447     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8448     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8450     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8452     doc.ClearSelection2 True
8453     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8454     Set feature = BreakCornerFeature(0.003#)
8455     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
8490     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8491     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8493     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8495     doc.ClearSelection2 True
8496     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8497     Set feature = BreakCornerFeature(0.005#)
8498     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8506     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8509     doc.ClearSelection2 True
8510     StartSketch "XY", Nothing, 0.0#
8511     p = LocalPoint(0.0#, 0.0#, 0.0#)
8512     q = LocalPoint(0.1#, 0.06#, 0.0#)
8513     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8514     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8516     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8517     EndEntity
8518     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8519     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8520     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8522     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8524     doc.SketchManager.InsertSketch True
8525     Set feature = NewestFeature()
8526     Remember "0", feature
8527     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8530     doc.ClearSelection2 True
8531     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8532     Remember "1", feature
8533     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8536     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8538     doc.ClearSelection2 True
8539     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8540     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8541     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8542     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8543     Set feature = BreakCornerFeature(0.003#)
8544     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8553     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8556     doc.ClearSelection2 True
8557     StartSketch "XY", Nothing, 0.0#
8558     p = LocalPoint(0.0#, 0.0#, 0.0#)
8559     q = LocalPoint(0.1#, 0.06#, 0.0#)
8560     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8561     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8563     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8564     EndEntity
8565     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8566     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8567     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8569     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8571     doc.SketchManager.InsertSketch True
8572     Set feature = NewestFeature()
8573     Remember "0", feature
8574     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8575     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8577     doc.ClearSelection2 True
8578     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8579     Remember "1", feature
8580     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8583     doc.ClearSelection2 True
8584     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8585     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8587     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8588     Remember "hole", feature
End Sub

Private Sub Build71()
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
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8663     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8664     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8666     doc.ClearSelection2 True
8667     StartSketch "XY", Nothing, 0.0#
8668     p = LocalPoint(0.0#, 0.0#, 0.0#)
8669     q = LocalPoint(0.1#, 0.06#, 0.0#)
8670     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8671     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8673     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8674     EndEntity
8675     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8676     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8677     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8679     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8681     doc.SketchManager.InsertSketch True
8682     Set feature = NewestFeature()
8683     Remember "0", feature
8684     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8685     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8687     doc.ClearSelection2 True
8688     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8689     Remember "1", feature
8690     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8693     doc.ClearSelection2 True
8694     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8695     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8697     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8698     Remember "hole", feature
8699     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8702     doc.ClearSelection2 True
8703     Set axis1 = WorldAxis(1, 0, 0)
8704     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8706     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8708     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8710     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8711     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8713     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8715     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8716     Remember "pattern", feature
8717     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8720     doc.ClearSelection2 True
8721     Set feature = ReferencePlane("YZ", 0.05#)
8722     Remember "4", feature
8723     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8726     doc.ClearSelection2 True
8727     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8729     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8731     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8732     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8734     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8735     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8737     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8739     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8740     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8751     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8754     doc.ClearSelection2 True
8755     StartSketch "XY", Nothing, 0.0#
8756     p = LocalPoint(0.0#, 0.0#, 0.0#)
8757     q = LocalPoint(0.1#, 0.06#, 0.0#)
8758     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8759     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8761     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8762     EndEntity
8763     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8764     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8765     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8767     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8769     doc.SketchManager.InsertSketch True
8770     Set feature = NewestFeature()
8771     Remember "0", feature
8772     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8775     doc.ClearSelection2 True
8776     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8777     Remember "1", feature
8778     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8781     doc.ClearSelection2 True
8782     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8783     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8785     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8786     Remember "hole", feature
8787     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8790     doc.ClearSelection2 True
8791     Set axis1 = WorldAxis(1, 0, 0)
8792     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8794     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8796     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8798     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8799     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8801     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8803     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8804     Remember "pattern", feature
8805     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8808     doc.ClearSelection2 True
8809     Set feature = ReferencePlane("YZ", 0.05#)
8810     Remember "4", feature
8811     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8814     doc.ClearSelection2 True
8815     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8817     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8819     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8820     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8822     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8823     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8825     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8827     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8828     Remember "5", feature
8829     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8830     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8832     doc.ClearSelection2 True
8833     Set feature = FoldedFlatPattern()
8834     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8840     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8843     doc.ClearSelection2 True
8844     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8845     Set feature = InsertComponent("P01a", "block", transform, True)
8846     Remember "0", feature
8847     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8848     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8850     doc.ClearSelection2 True
8851     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8852     Set feature = InsertComponent("P02a", "ring", transform, False)
8853     Remember "1", feature
End Sub

Private Sub Build75()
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
8873     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8876     doc.ClearSelection2 True
8877     Set feature = components("block")
8878     Ground feature, False
8879     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8885     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8888     doc.ClearSelection2 True
8889     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8890     Set feature = InsertComponent("P01a", "block", transform, True)
8891     Remember "0", feature
8892     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8893     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8895     doc.ClearSelection2 True
8896     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8897     Set feature = InsertComponent("P02a", "ring", transform, False)
8898     Remember "1", feature
8899     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8902     doc.ClearSelection2 True
8903     Set feature = components("ring")
8904     Ground feature, True
8905     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8911     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8914     doc.ClearSelection2 True
8915     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8916     Set feature = InsertComponent("P01a", "block", transform, True)
8917     Remember "0", feature
8918     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8921     doc.ClearSelection2 True
8922     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8923     Set feature = InsertComponent("P02a", "ring", transform, False)
8924     Remember "1", feature
8925     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8928     doc.ClearSelection2 True
8929     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8931     feature.Visible = 0
8932     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8938     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8941     doc.ClearSelection2 True
8942     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8943     Set feature = InsertComponent("P01a", "block", transform, True)
8944     Remember "0", feature
8945     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8948     doc.ClearSelection2 True
8949     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8950     Set feature = InsertComponent("P02a", "ring", transform, False)
8951     Remember "1", feature
8952     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8955     doc.ClearSelection2 True
8956     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
8958     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
8959     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
8965     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8966     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8968     doc.ClearSelection2 True
8969     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8970     Set feature = InsertComponent("P01a", "block", transform, True)
8971     Remember "0", feature
8972     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8975     doc.ClearSelection2 True
8976     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8977     Set feature = InsertComponent("P02a", "ring", transform, False)
8978     Remember "1", feature
8979     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8982     doc.ClearSelection2 True
8983     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8985     doc.ClearSelection2 True
8986     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8987     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8988     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8989     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
8995     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8998     doc.ClearSelection2 True
8999     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9000     Set feature = InsertComponent("P01a", "block", transform, True)
9001     Remember "0", feature
9002     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9003     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9005     doc.ClearSelection2 True
9006     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9007     Set feature = InsertComponent("P02a", "ring", transform, False)
9008     Remember "1", feature
9009     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9012     doc.ClearSelection2 True
9013     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9015     doc.ClearSelection2 True
9016     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9017     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9018     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9019     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
9025     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9028     doc.ClearSelection2 True
9029     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9030     Set feature = InsertComponent("P01a", "block", transform, True)
9031     Remember "0", feature
9032     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9035     doc.ClearSelection2 True
9036     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9037     Set feature = InsertComponent("P02a", "ring", transform, False)
9038     Remember "1", feature
9039     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9042     doc.ClearSelection2 True
9043     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9045     doc.ClearSelection2 True
9046     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9047     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9048     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9049     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
9055     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9058     doc.ClearSelection2 True
9059     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9060     Set feature = InsertComponent("P01a", "block", transform, True)
9061     Remember "0", feature
9062     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9065     doc.ClearSelection2 True
9066     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9067     Set feature = InsertComponent("P02a", "ring", transform, False)
9068     Remember "1", feature
9069     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9072     doc.ClearSelection2 True
9073     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9075     doc.ClearSelection2 True
9076     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9077     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9078     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9079     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
9085     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9086     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9088     doc.ClearSelection2 True
9089     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9090     Set feature = InsertComponent("P01a", "block", transform, True)
9091     Remember "0", feature
9092     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9095     doc.ClearSelection2 True
9096     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9097     Set feature = InsertComponent("P02a", "ring", transform, False)
9098     Remember "1", feature
9099     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9102     doc.ClearSelection2 True
9103     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9105     doc.ClearSelection2 True
9106     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9107     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9108     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
9109     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
9115     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9118     doc.ClearSelection2 True
9119     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9120     Set feature = InsertComponent("P01a", "block", transform, True)
9121     Remember "0", feature
9122     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9125     doc.ClearSelection2 True
9126     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9127     Set feature = InsertComponent("P02a", "ring", transform, False)
9128     Remember "1", feature
9129     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9132     doc.ClearSelection2 True
9133     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9135     doc.ClearSelection2 True
9136     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9137     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9138     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9139     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9145     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9148     doc.ClearSelection2 True
9149     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9150     Set feature = InsertComponent("P03a", "P03a", transform, True)
9151     Remember "0", feature
9152     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9153     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9155     doc.ClearSelection2 True
9156     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9157     Set feature = InsertComponent("P16a", "P16a", transform, False)
9158     Remember "1", feature
9159     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9160     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9162     doc.ClearSelection2 True
9163     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9165     doc.ClearSelection2 True
9166     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9167     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9168     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9169     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9171     doc.ClearSelection2 True
9172     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9173     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9174     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9175     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9181     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9184     doc.ClearSelection2 True
9185     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9186     Set feature = InsertComponent("P03a", "P03a", transform, True)
9187     Remember "0", feature
9188     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9191     doc.ClearSelection2 True
9192     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9193     Set feature = InsertComponent("P16a", "P16a", transform, False)
9194     Remember "1", feature
9195     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9198     doc.ClearSelection2 True
9199     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9201     doc.ClearSelection2 True
9202     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9203     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9204     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9205     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9207     doc.ClearSelection2 True
9208     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9209     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9210     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9211     Remember "2", feature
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
9223     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9226     doc.ClearSelection2 True
9227     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9228     Set feature = InsertComponent("P01a", "P01a", transform, True)
9229     Remember "0", feature
9230     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9233     doc.ClearSelection2 True
9234     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9235     Set feature = InsertComponent("P16a", "P16a", transform, False)
9236     Remember "1", feature
9237     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9240     doc.ClearSelection2 True
9241     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9242     tangentTry = 0
9243     tangentAlign = 1
9244     tangentLog = ""
9245     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9247         doc.ClearSelection2 True
9248         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9249         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9250         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9251         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9252         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9253         If tangentOk Then Exit Do
9254         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9255         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9257         doc.EditUndo2 1
9258         tangentAlign = 1 - tangentAlign
9259         tangentTry = tangentTry + 1
    Loop
9261     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9262     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9263     Remember "2", feature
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
9275     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9278     doc.ClearSelection2 True
9279     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9280     Set feature = InsertComponent("P01a", "P01a", transform, True)
9281     Remember "0", feature
9282     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9283     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9285     doc.ClearSelection2 True
9286     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9287     Set feature = InsertComponent("P16a", "P16a", transform, False)
9288     Remember "1", feature
9289     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9292     doc.ClearSelection2 True
9293     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9294     tangentTry = 0
9295     tangentAlign = 0
9296     tangentLog = ""
9297     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9299         doc.ClearSelection2 True
9300         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9301         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9302         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9303         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9304         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9305         If tangentOk Then Exit Do
9306         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9307         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9309         doc.EditUndo2 1
9310         tangentAlign = 1 - tangentAlign
9311         tangentTry = tangentTry + 1
    Loop
9313     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9314     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9315     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9324     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9327     doc.ClearSelection2 True
9328     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9329     Set feature = InsertComponent("P01a", "block", transform, True)
9330     Remember "0", feature
9331     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9334     doc.ClearSelection2 True
9335     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9336     Set feature = InsertComponent("P02a", "ring", transform, False)
9337     Remember "1", feature
9338     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9339     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9341     doc.ClearSelection2 True
9342     Set axis1 = WorldAxis(1, 0, 0)
9343     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9345     doc.ClearSelection2 True
9346     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9348     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9350     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9352     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9354     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9356     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9358     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9359     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9368     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9369     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9371     doc.ClearSelection2 True
9372     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9373     Set feature = InsertComponent("P01a", "block", transform, True)
9374     Remember "0", feature
9375     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9378     doc.ClearSelection2 True
9379     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9380     Set feature = InsertComponent("P02a", "ring", transform, False)
9381     Remember "1", feature
9382     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9385     doc.ClearSelection2 True
9386     Set axis1 = WorldAxis(1, 0, 0)
9387     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9389     doc.ClearSelection2 True
9390     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9392     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9394     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9396     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9398     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9400     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9402     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9403     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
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
9423     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9426     doc.ClearSelection2 True
9427     AddConfigurationState "second", Array("ring"), "master"
9428     Set feature = lastFeature
9429     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9435     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9438     doc.ClearSelection2 True
9439     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9440     Set feature = InsertComponent("P01a", "block", transform, True)
9441     Remember "0", feature
9442     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9445     doc.ClearSelection2 True
9446     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9447     Set feature = InsertComponent("P02a", "ring", transform, False)
9448     Remember "1", feature
9449     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9452     doc.ClearSelection2 True
9453     AddConfigurationState "second", Array("ring"), "second"
9454     Set feature = lastFeature
9455     Remember "2", feature
End Sub

Private Sub Build93()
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
9475     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9478     doc.ClearSelection2 True
9479     AddDisplayStateState "View1", Array("ring"), "Default"
9480     Set feature = lastFeature
9481     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9487     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9490     doc.ClearSelection2 True
9491     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9492     Set feature = InsertComponent("P01a", "block", transform, True)
9493     Remember "0", feature
9494     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9497     doc.ClearSelection2 True
9498     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9499     Set feature = InsertComponent("P02a", "ring", transform, False)
9500     Remember "1", feature
9501     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9504     doc.ClearSelection2 True
9505     AddDisplayStateState "View1", Array("ring"), "View1"
9506     Set feature = lastFeature
9507     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9514     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9517     doc.ClearSelection2 True
9518     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9519     Set feature = InsertComponent("P01a", "block", transform, True)
9520     Remember "0", feature
9521     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9524     doc.ClearSelection2 True
9525     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9526     Set feature = InsertComponent("P02a", "ring", transform, False)
9527     Remember "1", feature
9528     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9531     doc.ClearSelection2 True
9532     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9534     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9536     doc.GraphicsRedraw2
9537     Set feature = lastFeature
9538     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9545     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9548     doc.ClearSelection2 True
9549     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9550     Set feature = InsertComponent("P01a", "block", transform, True)
9551     Remember "0", feature
9552     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9555     doc.ClearSelection2 True
9556     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9557     Set feature = InsertComponent("P02a", "ring", transform, False)
9558     Remember "1", feature
9559     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9562     doc.ClearSelection2 True
9563     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9565     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9567     doc.GraphicsRedraw2
9568     Set feature = lastFeature
9569     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9576     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9579     doc.ClearSelection2 True
9580     StartSketch "XZ", Nothing, 0.0#
9581     p = LocalPoint(0.0#, 0.0#, 0.0#)
9582     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9583     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9585     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9586     EndEntity
9587     Require segment, "Sketch entity creation failed"
9588     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9590     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9592     doc.SketchManager.InsertSketch True
9593     Set feature = NewestFeature()
9594     Remember "axis_circle", feature
9595     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9598     doc.ClearSelection2 True
9599     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9600     Remember "curve", feature
9601     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9602     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9604     doc.ClearSelection2 True
9605     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9606     Remember "profile_plane", feature
9607     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9610     doc.ClearSelection2 True
9611     StartSketchOnFeature Ref("profile_plane")
9612     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9613     VerifyProfilePlane
9614     ProfileCentre p
9615     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9616     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9618     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9619     EndEntity
9620     Require segment, "Sketch entity creation failed"
9621     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9622     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9624     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9626     doc.SketchManager.InsertSketch True
9627     Set feature = NewestFeature()
9628     Remember "profile", feature
9629     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9632     doc.ClearSelection2 True
9633     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9635     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9636     Set feature = Ref("curve")
9637     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9639     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9640     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9647     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9650     doc.ClearSelection2 True
9651     StartSketch "XZ", Nothing, 0.0#
9652     p = LocalPoint(0.0#, 0.0#, 0.0#)
9653     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9654     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9656     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9657     EndEntity
9658     Require segment, "Sketch entity creation failed"
9659     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9661     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9663     doc.SketchManager.InsertSketch True
9664     Set feature = NewestFeature()
9665     Remember "axis_circle", feature
9666     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9667     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9669     doc.ClearSelection2 True
9670     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9671     Remember "curve", feature
9672     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9675     doc.ClearSelection2 True
9676     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9677     Remember "profile_plane", feature
9678     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9679     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9681     doc.ClearSelection2 True
9682     StartSketchOnFeature Ref("profile_plane")
9683     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9684     VerifyProfilePlane
9685     ProfileCentre p
9686     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9687     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9689     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9690     EndEntity
9691     Require segment, "Sketch entity creation failed"
9692     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9693     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9695     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9697     doc.SketchManager.InsertSketch True
9698     Set feature = NewestFeature()
9699     Remember "profile", feature
9700     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9703     doc.ClearSelection2 True
9704     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9706     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9707     Set feature = Ref("curve")
9708     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9710     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9711     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9718     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9719     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9721     doc.ClearSelection2 True
9722     StartSketch "XZ", Nothing, 0.0#
9723     p = LocalPoint(0.0#, 0.0#, 0.0#)
9724     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9725     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9727     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9728     EndEntity
9729     Require segment, "Sketch entity creation failed"
9730     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9732     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9734     doc.SketchManager.InsertSketch True
9735     Set feature = NewestFeature()
9736     Remember "axis_circle", feature
9737     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9738     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9740     doc.ClearSelection2 True
9741     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9742     Remember "curve", feature
9743     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9744     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9746     doc.ClearSelection2 True
9747     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9748     Remember "profile_plane", feature
9749     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9752     doc.ClearSelection2 True
9753     StartSketchOnFeature Ref("profile_plane")
9754     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9755     VerifyProfilePlane
9756     ProfileCentre p
9757     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9758     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9760     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9761     EndEntity
9762     Require segment, "Sketch entity creation failed"
9763     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9764     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9766     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9768     doc.SketchManager.InsertSketch True
9769     Set feature = NewestFeature()
9770     Remember "profile", feature
9771     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9774     doc.ClearSelection2 True
9775     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9777     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9778     Set feature = Ref("curve")
9779     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9781     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9782     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9789     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9792     doc.ClearSelection2 True
9793     StartSketch "XZ", Nothing, 0.0#
9794     p = LocalPoint(0.0#, 0.0#, 0.0#)
9795     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9796     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9798     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9799     EndEntity
9800     Require segment, "Sketch entity creation failed"
9801     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9803     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9805     doc.SketchManager.InsertSketch True
9806     Set feature = NewestFeature()
9807     Remember "axis_circle", feature
9808     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9809     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9811     doc.ClearSelection2 True
9812     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9813     Remember "curve", feature
9814     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9817     doc.ClearSelection2 True
9818     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9819     Remember "profile_plane", feature
9820     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9823     doc.ClearSelection2 True
9824     StartSketchOnFeature Ref("profile_plane")
9825     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9826     VerifyProfilePlane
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

Private Sub Build101()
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
9879     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9880     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9882     doc.ClearSelection2 True
9883     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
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
9896     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9897     VerifyProfilePlane
9898     ProfileCentre p
9899     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9900     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9902     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9903     EndEntity
9904     Require segment, "Sketch entity creation failed"
9905     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9906     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9908     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9910     doc.SketchManager.InsertSketch True
9911     Set feature = NewestFeature()
9912     Remember "profile", feature
9913     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9916     doc.ClearSelection2 True
9917     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9919     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9920     Set feature = Ref("curve")
9921     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9923     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9924     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9931     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9932     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9934     doc.ClearSelection2 True
9935     StartSketch "XZ", Nothing, 0.0#
9936     p = LocalPoint(0.0#, 0.0#, 0.0#)
9937     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9938     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9940     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9941     EndEntity
9942     Require segment, "Sketch entity creation failed"
9943     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9945     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9947     doc.SketchManager.InsertSketch True
9948     Set feature = NewestFeature()
9949     Remember "axis_circle", feature
9950     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9951     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9953     doc.ClearSelection2 True
9954     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9955     Remember "curve", feature
9956     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9959     doc.ClearSelection2 True
9960     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9961     Remember "profile_plane", feature
9962     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9965     doc.ClearSelection2 True
9966     StartSketchOnFeature Ref("profile_plane")
9967     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9968     VerifyProfilePlane
9969     ProfileCentre p
9970     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9971     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9973     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9974     EndEntity
9975     Require segment, "Sketch entity creation failed"
9976     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9977     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9979     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9981     doc.SketchManager.InsertSketch True
9982     Set feature = NewestFeature()
9983     Remember "profile", feature
9984     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9985     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9987     doc.ClearSelection2 True
9988     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9990     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9991     Set feature = Ref("curve")
9992     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9994     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9995     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10002     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10003     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10005     doc.ClearSelection2 True
10006     StartSketch "XZ", Nothing, 0.0#
10007     p = LocalPoint(0.0#, 0.0#, 0.0#)
10008     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10009     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10011     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10012     EndEntity
10013     Require segment, "Sketch entity creation failed"
10014     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10016     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10018     doc.SketchManager.InsertSketch True
10019     Set feature = NewestFeature()
10020     Remember "axis_circle", feature
10021     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10024     doc.ClearSelection2 True
10025     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10026     Remember "curve", feature
10027     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10030     doc.ClearSelection2 True
10031     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10032     Remember "profile_plane", feature
10033     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10034     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10036     doc.ClearSelection2 True
10037     StartSketchOnFeature Ref("profile_plane")
10038     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10039     VerifyProfilePlane
10040     ProfileCentre p
10041     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10042     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10044     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10045     EndEntity
10046     Require segment, "Sketch entity creation failed"
10047     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10048     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10050     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10052     doc.SketchManager.InsertSketch True
10053     Set feature = NewestFeature()
10054     Remember "profile", feature
10055     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10058     doc.ClearSelection2 True
10059     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10061     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10062     Set feature = Ref("curve")
10063     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10065     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10066     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10073     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10076     doc.ClearSelection2 True
10077     StartSketch "XZ", Nothing, 0.0#
10078     p = LocalPoint(0.0#, 0.0#, 0.0#)
10079     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10080     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10082     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10083     EndEntity
10084     Require segment, "Sketch entity creation failed"
10085     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10087     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10089     doc.SketchManager.InsertSketch True
10090     Set feature = NewestFeature()
10091     Remember "axis_circle", feature
10092     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10095     doc.ClearSelection2 True
10096     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10097     Remember "curve", feature
10098     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10101     doc.ClearSelection2 True
10102     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10103     Remember "profile_plane", feature
10104     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10107     doc.ClearSelection2 True
10108     StartSketchOnFeature Ref("profile_plane")
10109     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10110     VerifyProfilePlane
10111     ProfileCentre p
10112     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10113     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10115     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10116     EndEntity
10117     Require segment, "Sketch entity creation failed"
10118     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10119     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10121     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10123     doc.SketchManager.InsertSketch True
10124     Set feature = NewestFeature()
10125     Remember "profile", feature
10126     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10129     doc.ClearSelection2 True
10130     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10132     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10133     Set feature = Ref("curve")
10134     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10136     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10137     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10146     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10149     doc.ClearSelection2 True
10150     StartSketch "XZ", Nothing, 0.0#
10151     p = LocalPoint(0.0#, 0.0#, 0.0#)
10152     q = LocalPoint(0.04#, 0.0#, 0.0#)
10153     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10154     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10156     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10157     EndEntity
10158     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10160     segment.ConstructionGeometry = False
10161     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10162     p = LocalPoint(0.04#, 0.0#, 0.0#)
10163     q = LocalPoint(0.04#, 0.0#, 0.005#)
10164     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10165     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10167     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10168     EndEntity
10169     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10171     segment.ConstructionGeometry = False
10172     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10173     p = LocalPoint(0.04#, 0.0#, 0.005#)
10174     q = LocalPoint(0.005#, 0.0#, 0.005#)
10175     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10176     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10178     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10179     EndEntity
10180     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10182     segment.ConstructionGeometry = False
10183     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10184     p = LocalPoint(0.005#, 0.0#, 0.005#)
10185     q = LocalPoint(0.005#, 0.0#, 0.03#)
10186     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10187     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10189     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10190     EndEntity
10191     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10193     segment.ConstructionGeometry = False
10194     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10195     p = LocalPoint(0.005#, 0.0#, 0.03#)
10196     q = LocalPoint(0.0#, 0.0#, 0.03#)
10197     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10198     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10200     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10201     EndEntity
10202     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10204     segment.ConstructionGeometry = False
10205     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10206     p = LocalPoint(0.0#, 0.0#, 0.03#)
10207     q = LocalPoint(0.0#, 0.0#, 0.0#)
10208     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10209     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10211     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10212     EndEntity
10213     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10215     segment.ConstructionGeometry = False
10216     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10218     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10220     doc.SketchManager.InsertSketch True
10221     Set feature = NewestFeature()
10222     Remember "0", feature
10223     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10226     doc.ClearSelection2 True
10227     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10229     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10231     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10232     Remember "1", feature
10233     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10236     doc.ClearSelection2 True
10237     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10238     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10240     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10241     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10246     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10249     doc.ClearSelection2 True
10250     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10251     Set feature = doc
10252     Remember "0", feature
End Sub
